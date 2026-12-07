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

test('review fields are added once without overwriting existing columns', () => {
  const {context, tabs} = environment();
  const sheet = tabs.BenchmarkResults;
  sheet.rows = [['Run ID', 'Existing', 'Reviewer'], ['RUN-001', 'keep', 'Priya']];
  sheet.getLastColumn = () => Math.max(...sheet.rows.map(row => row.length));
  sheet.getMaxColumns = () => 26;
  sheet.getRange = (row, col, height = 1, width = 1) => ({
    getValues: () => [Array.from({length: width}, (_, i) => sheet.rows[row - 1][col - 1 + i] || '')],
    setValues: values => values[0].forEach((value, i) => { sheet.rows[row - 1][col - 1 + i] = value; })
  });
  context.addBenchmarkReviewFields();
  assert.deepEqual(sheet.rows[0], ['Run ID', 'Existing', 'Reviewer', 'Review Comment', 'Review Decision', 'Review Reason']);
  assert.deepEqual(sheet.rows[1], ['RUN-001', 'keep', 'Priya']);
  context.addBenchmarkReviewFields();
  assert.equal(sheet.rows[0].length, 6);
});

test('dashboard totals distinguish missing cost from zero and retain unfinished items', () => {
  const {context} = environment();
  const runs = [['Run ID'], ['RUN-1', 'Set B', 'model', 'medium', 'RUNNING']];
  const item = (verdict, status, tokens, ms, cost) => ['RUN-1', '', '', '', '', '', '', '', '', status, '', '', verdict, '', '', tokens, ms, '', cost];
  const output = context.buildBenchmarkDashboardRows_(runs, [[], item('AC', 'VERDICT_READY', 12, 50, 0), item('', 'QUEUED', 0, 0, '')]);
  assert.deepEqual(Array.from(output[1]).slice(5), [2, 1, 0, 1, 0, 12, 0, 1, 50]);
});

test('CSV quotes commas and prevents spreadsheet formulas', () => {
  const {context} = environment();
  const csv = context.benchmarkRowsToCsv_([['a,b', 'say "hi"', '=1+1']]);
  assert.equal(csv, '"a,b","say ""hi""","\'=1+1"');
});

test('comparison preserves existing report and refuses different sets', () => {
  const {context, tabs} = environment();
  const result = (run, set, verdict) => [run, set, 2, 'FCP001', '', '', '', '', '', '', '', '', verdict];
  tabs.BenchmarkResults.rows.push(result('RUN-001', 'BenchmarkSetA', 'AC'), result('RUN-002', 'BenchmarkSetA', 'WA'));
  context.buildBenchmarkRunComparisonReport('RUN-001', 'RUN-002');
  const report = tabs['BenchmarkComparison_RUN-001_RUN-002'];
  assert.equal(report.rows[1][6], 'AC→WA');
  assert.throws(() => context.buildBenchmarkRunComparisonReport('RUN-001', 'RUN-002'), /already exists/);
  tabs.BenchmarkResults.rows.push(result('RUN-003', 'BenchmarkSetB', 'AC'));
  assert.throws(() => context.buildBenchmarkRunComparisonReport('RUN-001', 'RUN-003'), /same benchmark set/);
});
