const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function environment() {
  const tabs = {};
  const sheet = rows => ({
    rows,
    getLastRow() { return this.rows.length; },
    getDataRange() { return {getValues: () => this.rows.map(row => row.slice())}; },
    appendRow(row) { this.rows.push(Array.from(row)); },
    getRange(row, col, height = 1) { return {
      getValue: () => (this.rows[row - 1] || [])[col - 1] || '',
      setValue: value => { this.rows[row - 1] ||= []; this.rows[row - 1][col - 1] = value; },
      getValues: () => this.rows.slice(row - 1, row - 1 + height).map(r => [r[col - 1]]),
      setValues: values => values.forEach((v, i) => { this.rows[row - 1 + i] = Array.from(v); })
    }; },
    setFrozenRows() {}
  });
  tabs.BenchmarkSetA = sheet([['header'], ...Array.from({length: 8}, (_, i) => ['', '', '', `FCP00${i + 1}`, `image${i}`, '', ''])]);
  tabs.BenchmarkRuns = sheet([['Run ID', 'Set Name', 'Model', 'Reasoning Level', 'Status', 'Started At', 'Finished At']]);
  tabs.BenchmarkResults = sheet([['Run ID']]);
  const ss = {getSheetByName: name => tabs[name] || null, insertSheet: name => (tabs[name] = sheet([]))};
  const context = vm.createContext({SpreadsheetApp: {openById: () => ss}});
  vm.runInContext(fs.readFileSync('benchmarkRuns.js', 'utf8'), context);
  return {context, tabs};
}

test('new pilot queues exactly the chosen five items', () => {
  const {context, tabs} = environment();
  context.createConfiguredBenchmarkRun('BenchmarkSetA', 'model', 'medium', 5);
  context.queueBenchmarkRun();
  assert.equal(tabs.BenchmarkResults.rows.length - 1, 5);
  assert.equal(tabs.BenchmarkRuns.rows[1][7], 5);
  assert.equal(tabs.BenchmarkResults.rows[5][2], 6);
});

test('sample size rejects out-of-range values', () => {
  const {context} = environment();
  assert.throws(() => context.createConfiguredBenchmarkRun('BenchmarkSetA', 'model', 'medium', 11), /between 1 and 10/);
});

test('comparison preserves existing report and refuses different sets', () => {
  const {context, tabs} = environment();
  const result = (run, set, verdict) => [run, set, 2, 'FCP001', '', '', '', '', '', '', '', '', verdict];
  tabs.BenchmarkRuns.rows.push(
    ['RUN-001', 'BenchmarkSetA', 'model', 'medium'],
    ['RUN-002', 'BenchmarkSetA', 'model', 'medium'],
    ['RUN-003', 'BenchmarkSetB', 'model', 'medium']
  );
  tabs.BenchmarkResults.rows.push(result('RUN-001', 'BenchmarkSetA', 'AC'), result('RUN-002', 'BenchmarkSetA', 'WA'));
  context.buildBenchmarkRunComparisonReport('RUN-001', 'RUN-002');
  const report = tabs['BenchmarkComparison_RUN-001_RUN-002'];
  assert.equal(report.rows[1][6], 'AC→WA');
  assert.throws(() => context.buildBenchmarkRunComparisonReport('RUN-001', 'RUN-002'), /already exists/);
  tabs.BenchmarkResults.rows.push(result('RUN-003', 'BenchmarkSetB', 'AC'));
  assert.throws(() => context.buildBenchmarkRunComparisonReport('RUN-001', 'RUN-003'), /same benchmark set/);
});

test('run summary counts verdicts, errors, tokens, time and cost', () => {
  const {context} = environment();
  const run = ['RUN-009', 'BenchmarkSetA', 'model', 'medium'];
  const item = (status, verdict, input, output, total, ms, cost) => {
    const row = Array(19).fill('');
    row[0] = 'RUN-009'; row[9] = status; row[12] = verdict;
    row[13] = input; row[14] = output; row[15] = total; row[16] = ms; row[18] = cost;
    return row;
  };
  const summary = context.calculateBenchmarkRunSummary_(run, [
    item('VERDICT_READY', 'AC', 10, 20, 30, 100, 0.001),
    item('VERDICT_READY', 'WA', 11, 21, 32, 200, 0.002),
    item('SUBMISSION_ERROR', '', 0, 0, 0, 0, 0)
  ]);
  assert.equal(summary.total, 3);
  assert.equal(summary.ac, 1);
  assert.equal(summary.wa, 1);
  assert.equal(summary.errors, 1);
  assert.equal(summary.inputTokens, 21);
  assert.equal(summary.totalTokens, 62);
  assert.equal(summary.responseTime, 300);
  assert.equal(summary.cost, 0.003);
  assert.equal(context.benchmarkRunStatusFromSummary_(summary), 'COMPLETED_WITH_ERRORS');
});
