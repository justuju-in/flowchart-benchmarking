const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

test('reruns preserve baseline records and queue each old submission once', () => {
  const ctx = vm.createContext({});
  vm.runInContext(fs.readFileSync('evaluationModelComparison.js', 'utf8'), ctx);
  const headers = Array.from({length: 30}, (_, i) => 'Column ' + i);
  Object.assign(headers, {4:'Status',5:'Code File URL',6:'Model Used',23:'Submission ID',25:'Verdict'});
  const row = Array(30).fill('');
  Object.assign(row, {0: 'time', 1: 'reviewer@example.org', 2: 'FCP002', 3: 'image', 4: 'VERDICT_READY', 5: 'old-code', 6: 'gemini-3.1-pro-preview-preview', 23: '23355', 25: 'AC'});
  const unchanged = row.slice();
  const duplicate = row.slice();
  const ignored = row.slice(); ignored[4] = 'DUPLICATE_IGNORED'; ignored[23] = 'other';
  const out = ctx.buildEvaluationModelReruns_(headers, [row, duplicate, ignored], 'gemini-3.8-flash');
  assert.equal(out.rows.length, 1);
  const queued = out.rows[0];
  assert.equal(queued[4], 'NEW');
  assert.equal(queued[5], '');
  assert.equal(queued[23], '');
  assert.equal(queued[out.headers.indexOf('Baseline Submission ID')], '23355');
  assert.equal(queued[out.headers.indexOf('Baseline Verdict')], 'AC');
  assert.equal(queued[out.headers.indexOf('Baseline Code URL')], 'old-code');
  assert.deepEqual(row, unchanged);
  assert.equal(ctx.buildEvaluationModelReruns_(out.headers, [row, queued], 'gemini-3.8-flash').rows.length, 0);
});
