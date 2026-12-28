const test=require('node:test'),assert=require('node:assert/strict');const {benchmarkEnvironment}=require('./fixtures/benchmark.cjs');
function fixture(){const env=benchmarkEnvironment();const run={status:'COMPLETED',setId:'Set A',datasetHash:'hash',promptVersion:'v1',promptHash:'prompt-hash',contestId:'dj-2',judgeBaseUrl:'https://judge.example/api',mappingFormat:'internal',mappingVersion:'mapping-hash',provider:'gemini',model:'gemini-test',reasoning:'medium'};const a={...run,id:'RUN-A'},b={...run,id:'RUN-B',provider:'openai',model:'gpt-test'};const head=Array.from({length:20},(_,i)=>i===19?'Flowchart File ID':'Column '+i);function item(id,n,verdict,status='VERDICT_READY'){const file=String(n).repeat(25);const r=Array(20).fill('');Object.assign(r,{0:id,7:id==='RUN-A'?a.model:b.model,8:'medium',3:'FCP001',4:'https://drive.google.com/open?id='+file,6:'AC',9:status,12:verdict,19:file});return r;}return {...env,a,b,head,item};}
test('completed comparison normalises equivalent verdicts and reports all six categories',()=>{const {ctx,a,b,head,item}=fixture();const data=[head,item(a.id,1,'Accepted'),item(b.id,1,'AC'),item(a.id,2,'AC'),item(b.id,2,'Wrong Answer'),item(a.id,3,'WA'),item(b.id,3,'AC'),item(a.id,4,'RTE'),item(b.id,4,'TLE'),item(a.id,5,'AC'),item(a.id,6,'AC'),item(b.id,6,'AC','ERROR')];const result=ctx.buildBenchmarkComparison_(a,b,data);assert.deepEqual({...result.totals},{SAME_VERDICT:1,'AC→WA':1,'WA→AC':1,OTHER_CHANGED:1,NOT_RUN:1,NOT_COMPARABLE:1});});
for(const field of ['datasetHash','promptVersion','promptHash','contestId','mappingVersion','setId','judgeBaseUrl','mappingFormat'])test('mismatched '+field+' blocks the report',()=>{const {ctx,a,b,head,item}=fixture();b[field]='changed';assert.throws(()=>ctx.buildBenchmarkComparison_(a,b,[head,item(a.id,1,'AC'),item(b.id,1,'AC')]),/differ/);});
test('unfinished runs, missing receipts, duplicate files and altered URLs are rejected',()=>{const {ctx,a,b,head,item}=fixture();const data=[head,item(a.id,1,'AC'),item(b.id,1,'AC')];a.status='RUNNING';assert.throws(()=>ctx.buildBenchmarkComparison_(a,b,data),/completed/);a.status='COMPLETED';a.datasetHash='';assert.throws(()=>ctx.buildBenchmarkComparison_(a,b,data),/missing datasetHash/);a.datasetHash='hash';assert.throws(()=>ctx.buildBenchmarkComparison_(a,b,[...data,item(a.id,1,'AC')]),/Duplicate/);data[1][4]='changed';assert.throws(()=>ctx.buildBenchmarkComparison_(a,b,data),/identity/);});
test('baseline verdict remains context, never a substitute for missing new verdict',()=>{const {ctx,a,b,head,item}=fixture();const out=ctx.buildBenchmarkComparison_(a,b,[head,item(a.id,1,'AC'),item(b.id,1,'','JUDGE_SUBMITTED')]);assert.equal(out.totals.NOT_COMPARABLE,1);assert.equal(out.totals['AC→WA'],0);});

test('read both judge fields from the run and fail closed on incomplete history', () => {
  const {ctx,a,b,head,item} = fixture();
  const fields = {'Judge Base URL':a.judgeBaseUrl,'Mapping Format':a.mappingFormat};
  const run = ctx.benchmarkComparisonRun_({row:[a.id],get:key=>fields[key]});
  assert.equal(run.judgeBaseUrl,a.judgeBaseUrl);
  assert.equal(run.mappingFormat,a.mappingFormat);
  for (const key of ['judgeBaseUrl','mappingFormat']) {
    assert.throws(()=>ctx.buildBenchmarkComparison_(a,{...b,[key]:''},[head,item(a.id,1,'AC'),item(b.id,1,'WA')]),/missing/);
  }
});

test('multi-contest runs require matching individual submission routes', () => {
  const {ctx,a,b,head,item} = fixture();
  a.contestId = b.contestId = 'one,two';
  head.push('Judge Submission Receipt');
  const data = [head,item(a.id,1,'AC'),item(b.id,1,'AC')];
  const compare = () => ctx.buildBenchmarkComparison_(a,b,data);
  assert.throws(compare,/Missing original contest/);
  const save = (i,contest,problem) => {
    const row = data[i];
    row[11] = String(i);
    row[20] = JSON.stringify({run:row[0],file:row[19],code:row[3],submission:row[11],judge:a.judgeBaseUrl,contest,problem});
  };
  save(1,'one','42');
  save(2,'two','42');
  assert.throws(compare,/original contest/);
  save(2,'one','43');
  assert.throws(compare,/original contest/);
  save(2,'one','42');
  assert.equal(compare().totals.SAME_VERDICT,1);
});
