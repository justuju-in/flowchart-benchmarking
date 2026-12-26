const test=require('node:test'),assert=require('node:assert/strict');
const {benchmarkEnvironment}=require('./fixtures/benchmark.cjs');
function complete(env,runId){const {ctx,tabs,ss}=env;tabs.BenchmarkResults.rows.slice(1).filter(r=>r[0]===runId).forEach(r=>{r[9]='VERDICT_READY';r[10]='code';r[11]='submission';r[12]='AC';r[13]=100;r[14]=30;r[15]=130;r[16]=50;r[18]=0.01;});ctx.refreshBenchmarkRunStatus_(ss,runId);}
test('fixed Set A queues every approved item and snapshots immutable identities',()=>{const {ctx,tabs}=benchmarkEnvironment();ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');ctx.queueBenchmarkRun();assert.equal(tabs.BenchmarkResults.rows.length,201);assert.equal(tabs.BenchmarkRunItems.rows.length,201);const col=tabs.BenchmarkResults.rows[0].indexOf('Flowchart File ID');assert.equal(tabs.BenchmarkResults.rows[1][col],'1'.repeat(25));assert.equal(tabs.BenchmarkRuns.rows[1][7],200);});
test('arbitrary sample size is rejected for fixed Set A and Set B',()=>{const {ctx}=benchmarkEnvironment();for(const set of ['BenchmarkSetA','BenchmarkSetB'])assert.throws(()=>ctx.createConfiguredBenchmarkRun(set,'gemini-test','medium',1),/Fixed datasets run in full/);});
test('fixed pilot always queues the same five saved files after source reordering',()=>{const {ctx,tabs}=benchmarkEnvironment();ctx.createFixedBenchmarkPilot();const files=tabs.BenchmarkPilotV1.rows.slice(1).map(r=>r[4]);tabs.BenchmarkSetA.rows.splice(1,tabs.BenchmarkSetA.rows.length-1,...tabs.BenchmarkSetA.rows.slice(1).reverse());for(let i=0;i<2;i++){ctx.createConfiguredBenchmarkRun('BenchmarkPilotV1','gemini-test','medium','all');ctx.queueBenchmarkRun();assert.deepEqual(tabs.BenchmarkResults.rows.slice(-5).map(r=>r[4]),files);}});
test('queue uses receipt snapshots, not current mutable source rows',()=>{const {ctx,tabs}=benchmarkEnvironment();ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');const expected=tabs.BenchmarkSetA.rows.slice(1).map(r=>r[4]);tabs.BenchmarkSetA.rows.splice(1);ctx.queueBenchmarkRun();assert.deepEqual(tabs.BenchmarkResults.rows.slice(1).map(r=>r[4]),expected);});
test('changed prompt or mapping blocks queue without changing existing results',()=>{for(const type of ['prompt','mapping']){const {ctx,tabs}=benchmarkEnvironment();ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');if(type==='prompt')ctx.getPrompt=()=> 'changed';else tabs.Meta.rows[1][1]=999;assert.throws(()=>ctx.queueBenchmarkRun(),/changed|drift/);assert.equal(tabs.BenchmarkResults.rows.length,1);}});
test('review fields append once and preserve previous reviewer cells',()=>{const {ctx,tabs}=benchmarkEnvironment();tabs.BenchmarkResults.rows[0].push('Reviewer');tabs.BenchmarkResults.rows.push(['OLD']);tabs.BenchmarkResults.rows[1][19]='Saved reviewer';ctx.addBenchmarkReviewFields();ctx.addBenchmarkReviewFields();assert.equal(tabs.BenchmarkResults.rows[0].filter(x=>x==='Reviewer').length,1);assert.equal(tabs.BenchmarkResults.rows[1][19],'Saved reviewer');});
test('CSV escapes quotes, commas and spreadsheet formulas',()=>{const {ctx}=benchmarkEnvironment();assert.equal(ctx.benchmarkRowsToCsv_([['a,b','say "hi"','=1+1']]),'"a,b","say ""hi""","\'=1+1"');});
test('full datasets require actual named review approval',()=>{const {ctx,tabs}=benchmarkEnvironment();tabs.BenchmarkDatasetReview.rows[1][5]='PENDING';assert.throws(()=>ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all'),/need a named reviewer/);assert.equal(tabs.BenchmarkRuns.rows.length,1);});
test('run receipt saves provider, model, prompt hash, mapping version and dataset hash',()=>{const {ctx,tabs}=benchmarkEnvironment();ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gpt-4.1','default','all');const headers=tabs.BenchmarkRuns.rows[0],row=tabs.BenchmarkRuns.rows[1];assert.equal(row[headers.indexOf('Provider')],'openai');for(const name of ['Dataset Hash','Prompt SHA256','Mapping Version'])assert.match(row[headers.indexOf(name)],/^[0-9a-f]{64}$/);});
test('summary aggregates verdicts and keeps unknown cost out of complete totals',()=>{const {ctx}=benchmarkEnvironment();const item=(status,v,cost)=>{const r=Array(19).fill('');Object.assign(r,{0:'RUN-1',9:status,12:v,13:10,14:20,15:30,16:100,18:cost});return r;};const rows=[item('VERDICT_READY','AC',0.1),item('QUEUED','', '')];const out=ctx.calculateBenchmarkRunSummary_(['RUN-1','Set','model','medium'],rows);assert.equal(out.ac,1);assert.equal(out.missingCost,1);assert.equal(out.cost,0.1);assert.equal(ctx.buildBenchmarkRunSummaryRows_([['RUN-1']],rows,new Date())[0][18],'');});
test('all-final children complete their parent and retain its first finish time',()=>{const env=benchmarkEnvironment();const {ctx,tabs}=env;ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');ctx.queueBenchmarkRun();complete(env,'RUN-001');const finished=tabs.BenchmarkRuns.rows[1][6];assert.equal(tabs.BenchmarkRuns.rows[1][4],'COMPLETED');complete(env,'RUN-001');assert.equal(tabs.BenchmarkRuns.rows[1][6],finished);});
test('all errors fail a parent; invalid statuses are not silently accepted',()=>{const {ctx}=benchmarkEnvironment();assert.equal(ctx.benchmarkRunStatusFromSummary_({total:2,ready:0,errors:2}),'FAILED');assert.equal(ctx.benchmarkRunStatusFromSummary_({total:1,ready:0,errors:0,invalidStatuses:1}),'FAILED');});
test('comparison aligns reordered items by file ID and preserves previous report versions',()=>{const env=benchmarkEnvironment();const {ctx,tabs}=env;for(let i=0;i<2;i++){ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');ctx.queueBenchmarkRun();complete(env,'RUN-00'+(i+1));tabs.BenchmarkSetA.rows.splice(1,tabs.BenchmarkSetA.rows.length-1,...tabs.BenchmarkSetA.rows.slice(1).reverse());}ctx.buildBenchmarkRunComparisonReport('RUN-001','RUN-002');const first=tabs.BenchmarkComparison_RUN001_RUN002;assert.equal(first,undefined);const key=Object.keys(tabs).find(k=>k.startsWith('BenchmarkComparison_'));assert.ok(key);const before=JSON.stringify(tabs[key].rows);assert.throws(()=>ctx.buildBenchmarkRunComparisonReport('RUN-001','RUN-002'),/already exists/);ctx.buildBenchmarkRunComparisonReport('RUN-001','RUN-002','refresh');assert.equal(JSON.stringify(tabs[key].rows),before);assert.ok(tabs[key+'_2']);});
test('copied workbook resolver respects explicit configuration',()=>{const {ctx,properties}=benchmarkEnvironment();assert.equal(ctx.getBenchmarkSpreadsheetId_(),'test-workbook');properties.BENCHMARK_SPREADSHEET_ID='explicit-workbook';assert.equal(ctx.getBenchmarkSpreadsheetId_(),'explicit-workbook');});
module.exports={complete};

test('existing submission IDs are never submitted twice even with inconsistent status',()=>{const {ctx,tabs}=benchmarkEnvironment();ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');ctx.queueBenchmarkRun();const row=tabs.BenchmarkResults.rows[1];row[9]='GENERATED';row[11]='already-submitted';assert.match(ctx.submitOneBenchmarkItem_('RUN-001',2),/Existing submission retained/);assert.equal(row[11],'already-submitted');assert.equal(row[9],'JUDGE_SUBMITTED');});
test('tampered model settings are rejected before generation or DOMjudge calls',()=>{const {ctx,tabs}=benchmarkEnvironment();ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');ctx.queueBenchmarkRun();tabs.BenchmarkResults.rows[1][7]='gpt-4.1';assert.throws(()=>ctx.generateOneBenchmarkItem_('RUN-001',2),/model\/reasoning drift/);assert.equal(tabs.BenchmarkResults.rows[1][9],'GENERATION_ERROR');});
test('a parent refresh failure cannot turn a saved submission into a retryable failure',()=>{const {ctx,tabs}=benchmarkEnvironment();ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');ctx.queueBenchmarkRun();const row=tabs.BenchmarkResults.rows[1];row[9]='GENERATED';row[10]='https://drive.google.com/open?id='+'z'.repeat(25);const hash=ctx.ensureEvaluationMetadataColumn_(tabs.BenchmarkResults,'Generated Code SHA256');row[hash-1]=ctx.benchmarkSha256_('print(1)');ctx.getFileIdFromUrl=ctx.benchmarkFileId_;ctx.DriveApp={getFileById:()=>({getBlob:()=>({getDataAsString:()=> 'print(1)'})})};let submits=0;ctx.submitToDomjudge=()=>{submits++;return 'sub-1';};ctx.refreshBenchmarkRunStatus_=()=>{throw new Error('Dashboard unavailable');};ctx.submitOneBenchmarkItem_('RUN-001',2);assert.equal(submits,1);assert.equal(row[11],'sub-1');assert.equal(row[9],'JUDGE_SUBMITTED');});

test('invalid item status is an error, never an accepted completed item',()=>{const {ctx}=benchmarkEnvironment();const r=Array(19).fill('');r[0]='RUN-X';r[9]='not-a-status';r[12]='AC';const summary=ctx.calculateBenchmarkRunSummary_(['RUN-X'],[r]);assert.equal(summary.ac,0);assert.equal(summary.errors,1);assert.equal(summary.invalidStatuses,1);assert.equal(ctx.benchmarkRunStatusFromSummary_(summary),'FAILED');});

test('the real prompt prefix is stored as literal text rather than a Sheet formula',()=>{const {ctx,tabs}=benchmarkEnvironment();ctx.getPrompt=()=> '=================TASK\nPreserve logic';ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');const index=tabs.BenchmarkRuns.rows[0].indexOf('Prompt Text');assert.equal(tabs.BenchmarkRuns.rows[1][index],'=================TASK\nPreserve logic');});

test('historical reconciliation does not fabricate a missing historical finish time',()=>{const {ctx,tabs,ss}=benchmarkEnvironment();ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');ctx.queueBenchmarkRun();tabs.BenchmarkResults.rows.slice(1).forEach(r=>{r[9]='VERDICT_READY';r[12]='AC';});ctx.refreshBenchmarkRunStatus_(ss,'RUN-001',{historical:true});assert.equal(tabs.BenchmarkRuns.rows[1][4],'COMPLETED');assert.equal(tabs.BenchmarkRuns.rows[1][6],'');});

test('only an untouched queue is QUEUED; mixed progress stays RUNNING until terminal', () => {
  const {ctx} = benchmarkEnvironment();
  const status = (...states) => {
    const rows = states.map(state => {
      const row = ['RUN-1'];
      row[9] = state;
      if (state === 'VERDICT_READY') row[12] = 'WA';
      return row;
    });
    return ctx.benchmarkRunStatusFromSummary_(ctx.calculateBenchmarkRunSummary_(['RUN-1'], rows));
  };
  assert.equal(status(),'NEW');
  assert.equal(status('QUEUED','QUEUED'),'QUEUED');
  for (const stage of ['GENERATING','PROCESSING','GENERATED','SUBMITTING','JUDGE_SUBMITTED']) {
    assert.equal(status(stage,'QUEUED'),'RUNNING');
    assert.equal(status(stage,'SUBMISSION_ERROR'),'RUNNING');
  }
  assert.equal(status('VERDICT_READY','QUEUED'),'RUNNING');
  assert.equal(status('GENERATION_ERROR','QUEUED'),'RUNNING');
  assert.equal(status('VERDICT_READY','VERDICT_READY'),'COMPLETED');
  assert.equal(status('VERDICT_READY','POLL_REVIEW_ERROR'),'COMPLETED_WITH_ERRORS');
  assert.equal(status('GENERATION_ERROR','SUBMISSION_ERROR'),'FAILED');
});

test('mark parent running before generation and do not signal early completion on failure', () => {
  const {ctx,tabs} = benchmarkEnvironment();
  ctx.createFixedBenchmarkPilot();
  ctx.createConfiguredBenchmarkRun('BenchmarkPilotV1','gemini-test','medium','all');
  ctx.queueBenchmarkRun();
  const run = tabs.BenchmarkRuns.rows[1];
  assert.equal(run[4],'QUEUED');
  let observed;
  ctx.getFileIdFromUrl = () => { observed = run[4]; throw new Error('fixture generation failure'); };
  assert.throws(()=>ctx.generateOneBenchmarkItem_('RUN-001'),/fixture generation failure/);
  assert.equal(observed,'RUNNING');
  assert.equal(run[4],'RUNNING');
  assert.ok(!run[6]);
  assert.ok(!tabs.BenchmarkNotifications);
});
