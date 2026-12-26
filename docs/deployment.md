# Reviewed deployment and verification

The tracked Apps Script target is the shared TEST project used in this work. Its ID must match the intended project in the browser and `.clasp.json`. Personal testing uses an ignored `.clasp.local.json` override; do not commit your personal target.

## Before deployment

1. Merge only reviewed scope changes. Run `node --test tests/*.test.cjs` and syntax checks.
2. Review the diff against current staging and confirm API keys are absent from source.
3. Confirm the target Script ID and notify the team before shared deployment. Do not silently modify someone else's project.
4. Commit the exact source being deployed. The plan is tied to that Git revision and exact file hashes.

## Plan and apply

The helper uses installed clasp authorization. It never reads Script Property values.

```bash
python3 tools/deploy_benchmark.py --script-id VERIFIED_SCRIPT_ID --plan
```

Review the generated local receipt, changed-file list and `live-before` backup under `.work/deployments`. The plan is read-only. Unexpected live-only files block deployment to prevent source deletion.

After reviewing the concrete payload:

```bash
python3 tools/deploy_benchmark.py --script-id VERIFIED_SCRIPT_ID --apply-plan PATH_TO_PLAN_JSON
```

The helper pulls again before push and stops if live code drifted after planning. It also stops if the local revision/content changed. It pushes a source-only payload, pulls it back, and compares every source hash. The receipt records the verified revision/readback. Script Properties, Sheet records, API keys and trigger settings are not changed by the deployment helper.

A source push updates the bound editor/menu/trigger code. It is not proof of a web-app or API-executable deployment, and it does not prove external API/judge requests work. Refresh the bound Sheet to rebuild its menu.

## Live verification

The read-only `benchmarkRuntimeInfo` function reports project/workbook identity, configured provider/model, presence booleans for keys, and feature presence. It does not return secret values. If the project is not API-executable, clasp cannot run this function remotely; use the editor only for this one-time verification, or verify source equality from the deployment readback.

Then use the approved fixed pilot. Check source receipts, generated artifact hash, usage, cost completeness, existing submission ID, final verdict, parent status, notification and reports. Paid Gemini/OpenAI and judge tests are separate acceptance work, gated on P0/P1 and human dataset approvals.

## Existing workers and history

New generation/submission needs an immutable run receipt. A legacy active worker without receipts is paused and logged rather than rewriting its queued items. Existing submission IDs and accepted results remain in place. Use the safe retry/poll path for existing submissions after confirming judge context. Do not relabel old row positions as new dataset results.

## Rollback

The receipt retains a full live source backup. Review the backup and current live hashes before any rollback. The helper refuses to roll back over unrelated live drift and refuses source deletion of newly added files. Such a rollback needs explicit file-by-file reconciliation by the code owner; do not bypass the guard with a force overwrite.

```bash
python3 tools/deploy_benchmark.py --script-id VERIFIED_SCRIPT_ID --rollback-plan PATH_TO_APPLIED_PLAN_JSON
```

Restoring source does not restore data, keys or trigger state. No data rollback is part of this procedure. Preserve new receipt columns and historical records even when selecting an earlier source version.

## Remaining human decisions

Actual named manual reviews, the approved existing dataset selection and approved model pricing cannot be fabricated by code. Dataset size is chosen by the team, with no fixed 200-item total or per-problem quota. Old size-policy properties are ignored; source rows and historical receipts do not need migration. Record decisions and acceptance results separately. A mocked test pass is not a human approval or a successful live paid run.
