const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function environment() {
  const tabs = {};
  const sheet = rows => ({
    rows,
    getLastRow() { return this.rows.length; },
    capacity: 25,
    getMaxRows() { return this.capacity; },
    insertRowsAfter(row, count) {
      assert.equal(row, this.capacity);
      this.capacity += count;
    },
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
  const context = vm.createContext({
    SpreadsheetApp: {openById: () => ss, flush() {}},
    LockService: {getScriptLock: () => ({waitLock() {}, releaseLock() {}})}
  });
  vm.runInContext(fs.readFileSync('benchmarkSets.js', 'utf8'), context);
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
  assert.throws(() => context.createConfiguredBenchmarkRun('BenchmarkSetA', 'model', 'medium', 11), /between 1 and 8/);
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

test('dashboard data aggregates run status, verdicts and cost', () => {
  const {context} = environment();
  const summaryRows = [
    ['RUN-001', 'BenchmarkSetA', 'model', 'medium', 'COMPLETED', 2, 0, 0, 0, 2, 2, 0, 0, 0, 0, 0, 10, 100, 0.01, 'now'],
    ['RUN-002', 'BenchmarkSetA', 'model', 'medium', 'RUNNING', 2, 1, 0, 0, 1, 0, 1, 0, 0, 0, 0, 20, 200, 0.02, 'now']
  ];
  const data = context.buildBenchmarkDashboardData_(summaryRows);
  assert.equal(data.metrics.totalRuns, 2);
  assert.equal(data.metrics.completed, 1);
  assert.equal(data.metrics.active, 1);
  assert.equal(data.metrics.ac, 2);
  assert.equal(data.metrics.wa, 1);
  assert.equal(data.metrics.cost, 0.03);
  assert.equal(data.rows[0][10], 1);
});

test('fixed pilot queues the same five mapped, unique flowcharts after the source changes', () => {
  const {context, tabs} = environment();
  tabs.Meta = {...tabs.BenchmarkSetA, rows: [['Problem', 'Judge ID']]};
  const source = tabs.BenchmarkSetA.rows;
  source.slice(1).forEach((row, index) => {
    row[4] = 'https://drive.google.com/open?id=' + String(index).repeat(25);
    if (index > 0) tabs.Meta.rows.push([row[3], index]);
    row[3] += ' Example problem title';
  });
  source[3][4] = source[2][4];
  context.createFixedBenchmarkPilot();
  const expected = ['FCP002', 'FCP004', 'FCP005', 'FCP006', 'FCP007'];
  assert.deepEqual(tabs.BenchmarkPilotV1.rows.slice(1).map(row => row[3]), expected);

  for (const model of ['first-model', 'second-model']) {
    context.createConfiguredBenchmarkRun('BenchmarkPilotV1', model, 'medium', 1);
    context.queueBenchmarkRun();
    assert.deepEqual(tabs.BenchmarkResults.rows.slice(-5).map(row => row[3]), expected);
    source.splice(1);
    assert.match(context.createFixedBenchmarkPilot(), /already exists/);
  }
});

test('queues a larger sample and a full set while preserving the fixed pilot', () => {
  const {context, tabs} = environment();
  const set = tabs.BenchmarkSetA;
  for (let i = 9; i <= 50; i++) {
    set.rows.push(['', '', '', 'FCP' + String(i).padStart(3, '0') + ' Example title', 'image' + i, '', '']);
  }
  tabs.BenchmarkSetB = {...set, rows: set.rows.slice(0, 9)};
  for (const [name, size, expected] of [
    ['BenchmarkSetA', 20, 20],
    ['BenchmarkSetA', 'all', 50],
    ['BenchmarkSetB', 'all', 8]
  ]) {
    const before = tabs.BenchmarkResults.rows.length;
    context.createConfiguredBenchmarkRun(name, 'model', 'medium', size);
    context.queueBenchmarkRun();
    const queued = tabs.BenchmarkResults.rows.slice(before);
    assert.equal(queued.length, expected);
    assert.ok(tabs.BenchmarkResults.getMaxRows() >= before + expected);
    assert.equal(queued.at(-1)[3], 'FCP' + String(expected).padStart(3, '0'));
  }
});

test('run creation and queueing use the configured copied workbook', () => {
  const {context, tabs} = environment();
  const open = context.SpreadsheetApp.openById;
  const opened = [];
  context.PropertiesService = {getScriptProperties: () => ({getProperty: name => name === 'BENCHMARK_SPREADSHEET_ID' ? 'configured-copy' : ''})};
  context.SpreadsheetApp.getActiveSpreadsheet = () => ({getId: () => 'another-bound-workbook'});
  context.SpreadsheetApp.openById = id => { opened.push(id); return open(id); };
  context.createConfiguredBenchmarkRun('BenchmarkSetA', 'model', 'medium', 1);
  context.queueBenchmarkRun();
  assert.deepEqual(opened, ['configured-copy', 'configured-copy']);
  assert.equal(tabs.BenchmarkResults.rows.length, 2);
});

test('unconfigured copied workbook is used instead of the historical default', () => {
  const {context} = environment();
  const open = context.SpreadsheetApp.openById;
  const opened = [];
  context.SpreadsheetApp.getActiveSpreadsheet = () => ({getId: () => 'bound-copy'});
  context.SpreadsheetApp.openById = id => { opened.push(id); return open(id); };
  context.createConfiguredBenchmarkRun('BenchmarkSetA', 'model', 'medium', 1);
  assert.deepEqual(opened, ['bound-copy']);
});
