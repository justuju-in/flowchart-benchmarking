const test=require('node:test'),assert=require('node:assert/strict');
const {benchmarkEnvironment}=require('./fixtures/benchmark.cjs');

function approvedSelection(count) {
  const env=benchmarkEnvironment(),{tabs}=env;
  const header=tabs.BenchmarkSetA.rows[0];
  const rows=Array.from({length:count},(_,i)=>{
    const code='FCP'+String(i%7+1).padStart(3,'0');
    return ['Historical source',i+1,'',code,'https://drive.google.com/open?id='+String(i+1).padStart(25,'0'),String(5000+i),'AC','','Reviewed selection'];
  });
  tabs.BenchmarkSetA.rows=[header,...rows];
  tabs.BenchmarkDatasetReview.rows=[tabs.BenchmarkDatasetReview.rows[0],...rows.map(r=>[
    'BenchmarkSetA',env.ctx.benchmarkFileId_(r[4]),r[3],'AC','Fixture reviewer','APPROVED','Fixture trace verified','2026-12-26'
  ])];
  return env;
}

for(const count of [1,8,37,150,237])test('approved Set A with '+count+' items queues its full actual selection without per-problem quotas',()=>{
  const {ctx,tabs}=approvedSelection(count);
  const sourceBefore=JSON.stringify(tabs.BenchmarkSetA.rows),setBBefore=JSON.stringify(tabs.BenchmarkSetB.rows);
  ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');
  ctx.queueBenchmarkRun();
  assert.equal(tabs.BenchmarkRuns.rows[1][7],count);
  assert.equal(tabs.BenchmarkRunItems.rows.length-1,count);
  assert.equal(tabs.BenchmarkResults.rows.length-1,count);
  assert.equal(JSON.stringify(tabs.BenchmarkSetA.rows),sourceBefore);
  assert.equal(JSON.stringify(tabs.BenchmarkSetB.rows),setBBefore);
});

test('legacy size properties are ignored and are not rewritten',()=>{
  for(const policy of [undefined,'25x8','40x5','obsolete']){
    const {ctx,tabs,properties}=approvedSelection(150);
    if(policy===undefined)delete properties.BENCHMARK_SET_A_POLICY;
    else properties.BENCHMARK_SET_A_POLICY=policy;
    ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');
    assert.equal(tabs.BenchmarkRuns.rows[1][7],150);
    assert.equal(properties.BENCHMARK_SET_A_POLICY,policy);
  }
});

test('variable size does not bypass full-selection or named-review requirements',()=>{
  const {ctx,tabs}=approvedSelection(37);
  assert.throws(()=>ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium',5),/Fixed datasets run in full/);
  tabs.BenchmarkDatasetReview.rows[1][5]='PENDING';
  assert.throws(()=>ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all'),/need a named reviewer/);
  assert.equal(tabs.BenchmarkRuns.rows.length,1);
});
