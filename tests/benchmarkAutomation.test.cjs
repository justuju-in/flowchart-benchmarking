const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');

function automation() {
  const rows = [Array.from({length:19},(_,i)=>'Column '+i), ['RUN-001'], ['RUN-001'], ['RUN-002']];
  rows.slice(1).forEach(row => { row[9] = 'QUEUED'; });
  const sheet = {
    getDataRange: () => ({getValues: () => rows.map(row => row.slice())}),
    getRange: (row, col) => ({setValue: value => { rows[row - 1][col - 1] = value; }})
  };
  const props = new Map();
  const properties = {
    getProperty: key => props.get(key),
    setProperty: (key, value) => props.set(key, value),
    deleteProperty: key => props.delete(key)
  };
  const triggers = [];
  const calls = [];
  const alerts = [];
  let sequence = 0;
  const context = vm.createContext({
    BENCHMARK_SPREADSHEET_ID: 'test',
    console: {warn: () => {}},
    SpreadsheetApp: {
      openById: () => ({getSheetByName: () => sheet}),
      flush() {},
      getUi: () => ({alert: message => alerts.push(message)})
    },
    LockService: {getScriptLock: () => ({waitLock() {}, tryLock: () => true, releaseLock() {}})},
    PropertiesService: {getScriptProperties: () => properties},
    ScriptApp: {
      newTrigger: name => ({timeBased: () => ({everyMinutes: () => ({create: () => {
        const id = String(++sequence);
        const trigger = {getUniqueId: () => id, getHandlerFunction: () => name};
        triggers.push(trigger);
        return trigger;
      }})})}),
      getProjectTriggers: () => triggers,
      deleteTrigger: trigger => triggers.splice(triggers.indexOf(trigger), 1)
    },
    validateBenchmarkRun: id => calls.push(['validate', id]),
    assertBenchmarkRunFresh_: ()=>true,
    recordBenchmarkRuntimeIssue_: (_,id,reason)=>calls.push(['runtime-review',id,reason]),
    generateOneBenchmarkItem_: id => {
      calls.push(['generate', id]);
      rows.find(row => row[0] === id && row[9] === 'QUEUED')[9] = 'GENERATED';
    },
    submitOneBenchmarkItem_: id => {
      calls.push(['submit', id]);
      rows.find(row => row[0] === id && row[9] === 'GENERATED')[9] = 'JUDGE_SUBMITTED';
    },
    pollOneBenchmarkVerdict_: (id, row) => {
      calls.push(['poll', id, row]);
      if (row === 3 || calls.filter(call => call[0] === 'poll' && call[2] === row).length > 1) {
        rows[row - 1][9] = 'VERDICT_READY';
      }
    },
    refreshBenchmarkRunStatus_: (_, id) => calls.push(['status', id]),
    refreshBenchmarkDashboard: () => calls.push(['dashboard'])
  });
  vm.runInContext(fs.readFileSync('evaluationProvider.js', 'utf8'), context);
  vm.runInContext(fs.readFileSync('benchmarkAutomation.js', 'utf8'), context);
  return {context, rows, calls, props, alerts, triggers};
}

test('automatic processing advances one run, rotates pending polls and cleans up', () => {
  const {context, rows, calls, triggers, props} = automation();
  assert.match(context.startBenchmarkAutomation_('RUN-001'), /scheduled/);
  assert.throws(() => context.startBenchmarkAutomation_('RUN-002'), /already processing/);
  assert.throws(() => context.withManualBenchmarkAction_('RUN-001', () => {}), /Stop automatic processing/);

  const event = {triggerUid: triggers[0].getUniqueId()};
  for (let i = 0; i < 8; i++) context.benchmarkAutomationTick(event);
  assert.deepEqual(rows.slice(1).map(row => row[9]), ['VERDICT_READY', 'VERDICT_READY', 'QUEUED']);
  assert.deepEqual(calls.filter(call => call[0] === 'poll').map(call => call[2]), [2, 3, 2]);
  assert.deepEqual(calls.slice(-2), [['status', 'RUN-001'], ['dashboard']]);
  assert.equal(triggers.length, 0);
  assert.equal(props.size, 0);
});

test('stop and resume leaves ambiguous submissions for review instead of submitting twice', () => {
  const {context, rows, calls, alerts, triggers} = automation();
  context.startBenchmarkAutomation_('RUN-001');
  const oldEvent = {triggerUid: triggers[0].getUniqueId()};
  context.stopAutomaticBenchmarkFromMenu();
  assert.match(alerts[0], /stopped/);
  assert.equal(rows[1][9], 'QUEUED');

  rows[1][9] = 'SUBMITTING';
  rows[1][11] = 'prior-submission';
  rows[2][9] = 'VERDICT_READY';
  context.startBenchmarkAutomation_('RUN-001');
  context.benchmarkAutomationTick(oldEvent);
  assert.equal(rows[1][9], 'SUBMITTING');
  context.benchmarkAutomationTick({triggerUid: triggers[0].getUniqueId()});
  assert.equal(rows[1][9], 'AUTOMATION_REVIEW_ERROR');
  assert.equal(rows[1][11], 'prior-submission');
  assert.match(rows[1][17], /Check Drive or DOMjudge/);
  assert.equal(calls.some(call => call[0] === 'submit'), false);
  assert.equal(triggers.length, 0);
});

test('per-item timeout polls once, preserves submission and ends only that item', () => {
  const {context, rows, calls, triggers} = automation();
  rows[0] = ['','','','','','','','','','','','','','','','','','','','Poll Started At'];
  rows[1][9]='JUDGE_SUBMITTED';rows[1][11]='pending-submission';rows[1][19]=new Date(Date.now()-3*60*60*1000);
  rows[2][9]='VERDICT_READY';context.pollOneBenchmarkVerdict_=()=>calls.push(['poll']);
  context.startBenchmarkAutomation_('RUN-001');
  context.benchmarkAutomationTick({triggerUid:triggers[0].getUniqueId()});
  assert.equal(rows[1][9],'VERDICT_TIMEOUT_ERROR');assert.equal(rows[1][11],'pending-submission');
  assert.equal(calls.filter(c=>c[0]==='poll').length,1);assert.equal(triggers.length,0);
});

test('150 immediately available verdicts all complete despite more than two hours of scheduler time',()=>{
 const {context,rows,triggers}=automation();rows.splice(0,rows.length,Array.from({length:19},(_,i)=>'Column '+i),...Array.from({length:150},()=>{const r=['RUN-001'];r[9]='JUDGE_SUBMITTED';return r;}));
 let clock=1000;const NativeDate=Date;class ClockDate extends NativeDate {static now(){return clock;}}context.Date=ClockDate;
 context.pollOneBenchmarkVerdict_=(_,row)=>{rows[row-1][9]='VERDICT_READY';};
 context.startBenchmarkAutomation_('RUN-001');const event={triggerUid:triggers[0].getUniqueId()};
 for(let i=0;i<151;i++){context.benchmarkAutomationTick(event);clock+=60000;}
 assert.equal(rows.slice(1).filter(r=>r[9]==='VERDICT_READY').length,150);assert.equal(triggers.length,0);
});

test('an available verdict is collected even after that item polling deadline',()=>{
 const {context,rows,triggers}=automation();rows[0]=Array(20).fill('');rows[0][19]='Poll Started At';rows[1][9]='JUDGE_SUBMITTED';rows[1][19]=new Date(Date.now()-3*60*60*1000);rows[2][9]='VERDICT_READY';
 context.pollOneBenchmarkVerdict_=(_,row)=>{rows[row-1][9]='VERDICT_READY';};context.startBenchmarkAutomation_('RUN-001');context.benchmarkAutomationTick({triggerUid:triggers[0].getUniqueId()});assert.equal(rows[1][9],'VERDICT_READY');
});

test('automation uses the configured spreadsheet resolver for start and scheduled work', () => {
  const {context, triggers} = automation();
  const original = context.SpreadsheetApp.openById;
  const opened = [];
  context.getBenchmarkSpreadsheetId_ = () => 'configured-copy';
  context.SpreadsheetApp.openById = id => { opened.push(id); return original(id); };
  context.startBenchmarkAutomation_('RUN-001');
  context.benchmarkAutomationTick({triggerUid: triggers[0].getUniqueId()});
  assert.deepEqual(opened, ['configured-copy', 'configured-copy']);
});

test('automatic timer pins the bound spreadsheet without replacing an explicit destination', () => {
  const {context, props} = automation();
  context.SpreadsheetApp.getActiveSpreadsheet = () => ({getId: () => 'bound-copy'});
  context.startBenchmarkAutomation_('RUN-001');
  assert.equal(props.get('BENCHMARK_SPREADSHEET_ID'), 'bound-copy');
  context.stopAutomaticBenchmarkFromMenu();
  props.set('BENCHMARK_SPREADSHEET_ID', 'explicit-copy');
  context.startBenchmarkAutomation_('RUN-001');
  assert.equal(props.get('BENCHMARK_SPREADSHEET_ID'), 'explicit-copy');
});

test('a legacy active worker without receipts pauses without rewriting its items',()=>{const {context,rows,calls,triggers}=automation();context.startBenchmarkAutomation_('RUN-001');context.assertBenchmarkRunFresh_=()=>{throw new Error('Legacy run lacks receipts');};context.benchmarkAutomationTick({triggerUid:triggers[0].getUniqueId()});assert.equal(rows[1][9],'QUEUED');assert.equal(calls.some(c=>c[0]==='generate'||c[0]==='submit'),false);assert.equal(calls.some(c=>c[0]==='runtime-review'),true);assert.equal(triggers.length,0);});
