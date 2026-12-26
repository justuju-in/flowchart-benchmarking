#!/usr/bin/env python3
"""Receipt-based clasp deployment. Source only: never reads Script Property values."""
import argparse, datetime, hashlib, json, pathlib, re, subprocess, sys, tempfile
ROOT = pathlib.Path(__file__).resolve().parents[1]
WORK = ROOT / '.work' / 'deployments'

def run(args, cwd=ROOT):
    result = subprocess.run(args, cwd=cwd, text=True, capture_output=True, timeout=120)
    if result.returncode:
        text = result.stdout + result.stderr
        if 'invalid_grant' in text or 'invalid_rapt' in text:
            raise RuntimeError('Google authorization requires re-verification; no deployment was performed.')
        raise RuntimeError('Command failed: ' + args[0] + ' ' + args[1] + '. Inspect your local CLI session. No secrets are printed here.')
    return result.stdout

def digest(text, name):
    if name.endswith('.json'):
        text = json.dumps(json.loads(text), sort_keys=True, separators=(',', ':'))
    return hashlib.sha256(text.replace('\r\n', '\n').encode()).hexdigest()

def sources_from(directory):
    result = {}
    for path in directory.rglob('*'):
        if not path.is_file() or path.suffix not in ('.js', '.gs', '.json') or path.name.startswith('.'):
            continue
        rel = str(path.relative_to(directory))
        if rel.endswith('.gs'):
            rel = rel[:-3] + '.js'
        result[rel] = digest(path.read_text(), rel)
    return result

def source_files():
    files = run(['git', 'ls-files']).splitlines()
    return [name for name in files if (name.endswith(('.js', '.gs')) or name == 'appsscript.json') and not name.startswith(('tests/', 'tools/', '.work/'))]

def pull_snapshot(script_id, folder):
    folder.mkdir(parents=True, exist_ok=True)
    (folder / '.clasp.json').write_text(json.dumps({'scriptId': script_id, 'rootDir': '.'}))
    run(['clasp', 'pull'], folder)
    return sources_from(folder)

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--script-id', required=True)
    parser.add_argument('--plan', action='store_true')
    parser.add_argument('--apply-plan', type=pathlib.Path)
    parser.add_argument('--rollback-plan', type=pathlib.Path)
    args = parser.parse_args()
    configured = json.loads((ROOT / '.clasp.json').read_text()).get('scriptId')
    if configured != args.script_id:
        raise RuntimeError('Target Script ID differs from this checkout configuration. Stop and verify the personal/shared target.')
    if sum([args.plan, bool(args.apply_plan), bool(args.rollback_plan)]) != 1:
        raise RuntimeError('Choose exactly one deployment action.')
    WORK.mkdir(parents=True, exist_ok=True)
    stamp = datetime.datetime.now(datetime.timezone.utc).strftime('%Y%m%dT%H%M%SZ')
    folder = pathlib.Path(tempfile.mkdtemp(prefix=stamp+'-', dir=WORK))
    if args.plan:
        local_dirty = run(['git', 'status', '--porcelain', '--untracked-files=no']).strip()
        if local_dirty:
            raise RuntimeError('Commit the reviewed source before preparing its deployment receipt.')
        names = source_files()
        for name in names:
            text = (ROOT / name).read_text()
            if re.search(r'(?:sk-[A-Za-z0-9_-]{20,}|AIza[A-Za-z0-9_-]{25,})', text):
                raise RuntimeError('A secret-shaped literal was detected in source; deployment blocked.')
        local = {name: digest((ROOT / name).read_text(), name) for name in names}
        live = pull_snapshot(args.script_id, folder / 'live-before')
        live_only = sorted(set(live) - set(local))
        if live_only:
            raise RuntimeError('Live-only source files would be removed. Review and preserve them first: ' + ', '.join(live_only))
        changes = sorted(name for name in local if local.get(name) != live.get(name))
        record = {'scriptId': args.script_id, 'gitRevision': run(['git', 'rev-parse', 'HEAD']).strip(),
                  'createdAt': datetime.datetime.now(datetime.timezone.utc).isoformat(), 'sourceHashes': local,
                  'liveBeforeHashes': live, 'backupDirectory': str(folder / 'live-before'), 'changedFiles': changes}
        target = folder / 'plan.json'
        target.write_text(json.dumps(record, indent=2))
        print('Deployment plan saved:', target)
        print('Source files:', len(local), 'Changed/new files:', len(changes))
        print('No code was pushed. Review the receipt and backup before applying.')
        return
    receipt_path = args.apply_plan or args.rollback_plan
    receipt = json.loads(receipt_path.read_text())
    if receipt['scriptId'] != args.script_id:
        raise RuntimeError('Receipt target mismatch.')
    current = pull_snapshot(args.script_id, folder / 'live-current')
    if args.apply_plan:
        if current != receipt['liveBeforeHashes']:
            raise RuntimeError('Live source drifted after the plan; no code was pushed. Make a fresh reviewed plan.')
        if run(['git', 'rev-parse', 'HEAD']).strip() != receipt['gitRevision']:
            raise RuntimeError('Git revision changed after review; make a fresh plan.')
        source_dir = ROOT
        expected = receipt['sourceHashes']
        names = sorted(expected)
    else:
        if not receipt.get('appliedSourceHashes') or current != receipt['appliedSourceHashes']:
            raise RuntimeError('Current live code does not match this applied receipt; automatic rollback blocked to preserve others changes.')
        source_dir = pathlib.Path(receipt['backupDirectory'])
        expected = receipt['liveBeforeHashes']
        # Rollback retains new files as well: source deletion is never automatic.
        if set(current) - set(expected):
            raise RuntimeError('Rollback would remove added source files. Review the saved backup and explicitly reconcile them; no code was deleted.')
        names = sorted(expected)
    payload = folder / 'payload'
    payload.mkdir()
    for name in names:
        path = source_dir / name
        if not path.exists() and name.endswith('.js'):
            path = source_dir / (name[:-3] + '.gs')
        if not path.exists() or digest(path.read_text(), name) != expected[name]:
            raise RuntimeError('Source changed after review: ' + name)
        dest = payload / name
        dest.parent.mkdir(parents=True, exist_ok=True)
        dest.write_text(path.read_text())
    (payload / '.clasp.json').write_text(json.dumps({'scriptId': args.script_id, 'rootDir': '.'}))
    run(['clasp', 'push', '--force'], payload)
    after = pull_snapshot(args.script_id, folder / 'live-after')
    if after != expected:
        raise RuntimeError('Post-push readback differs from the reviewed payload. Backup retained; investigate before running workloads.')
    receipt['appliedSourceHashes'] = after
    receipt['verifiedAt'] = datetime.datetime.now(datetime.timezone.utc).isoformat()
    receipt['lastReadbackDirectory'] = str(folder / 'live-after')
    receipt_path.write_text(json.dumps(receipt, indent=2))
    print('Source push and readback verified. Script Properties, Sheet rows and trigger configuration were not changed by this tool.')

if __name__ == '__main__':
    try:
        main()
    except (RuntimeError, subprocess.TimeoutExpired) as error:
        print(str(error), file=sys.stderr)
        sys.exit(1)
