const test = require('node:test');
const assert = require('node:assert/strict');
const vm = require('node:vm');
const fs = require('node:fs');
const {benchmarkEnvironment} = require('./fixtures/benchmark.cjs');

function judge() {
  const env = benchmarkEnvironment();
  const {ctx} = env;
  for (const file of ['apiUtils.js', 'domjudge.js', 'poll.js']) {
    vm.runInContext(fs.readFileSync(file, 'utf8'), ctx, {filename:file});
  }
  ctx.logEvent = () => {};
  return env;
}

test('one contest requires a real GET and distinguishes absent from unverified', () => {
  const {ctx} = judge();
  const cfg = ctx.getConfig();
  const route = () => ctx.getDomjudgeContestForProblem_('42', cfg);
  ctx.makeDomjudgeRequest = (url, options) => {
    assert.match(url, /dj-2\/problems$/);
    assert.equal(options.method.toLowerCase(), 'get');
    return {success:true, json:[{id:42}]};
  };
  assert.equal(route(), 'dj-2');
  ctx.makeDomjudgeRequest = () => ({success:true, json:[]});
  assert.throws(route, /not present/);
  for (const response of [{success:false,code:401},{success:true,json:{}},{success:true,json:[{}]}]) {
    ctx.makeDomjudgeRequest = () => response;
    assert.throws(route, /Could not verify/);
  }
  ctx.makeDomjudgeRequest = () => { throw Error('network'); };
  assert.throws(route, /Could not verify/);
});

test('multiple contests must have exactly one match and all catalogs must be readable', () => {
  const {ctx} = judge();
  const cfg = {...ctx.getConfig(),domjudgeContestIds:'a,b'};
  let calls = 0;
  const catalog = new Map();
  ctx.makeDomjudgeRequest = url => ({success:true,json:[{id: ++calls}]});
  for (const [id,contest] of [[1,'a'],[2,'b']]) assert.equal(ctx.getDomjudgeContestForProblem_(id,cfg,catalog),contest);
  assert.equal(calls,2);
  ctx.makeDomjudgeRequest = () => ({success:true,json:[{id:1}]});
  assert.throws(() => ctx.getDomjudgeContestForProblem_(1,cfg), /multiple/);
  ctx.makeDomjudgeRequest = url => url.endsWith('/b/problems') ? {success:false,code:403} : {success:true,json:[{id:1}]};
  assert.throws(() => ctx.getDomjudgeContestForProblem_(1,cfg), /verify.*403/);
});

function submitted() {
  const env = judge();
  const {ctx, tabs, properties} = env;
  properties.DOMJUDGE_CONTEST_IDS = 'one,two';
  properties.DOMJUDGE_PROBLEM_ID_FORMAT = 'internal';
  ctx.createFixedBenchmarkPilot();
  ctx.createConfiguredBenchmarkRun('BenchmarkPilotV1','gemini-test','medium','all');
  ctx.queueBenchmarkRun();
  const sheet = tabs.BenchmarkResults;
  const row = sheet.rows[1];
  row[9] = 'GENERATED';
  row[10] = 'https://drive.google.com/open?id=' + 'z'.repeat(25);
  const column = ctx.ensureEvaluationMetadataColumn_(sheet, 'Generated Code SHA256');
  row[column - 1] = ctx.benchmarkSha256_('print(1)');
  ctx.getFileIdFromUrl = ctx.benchmarkFileId_;
  ctx.DriveApp = {getFileById:()=>({getBlob:()=>({getDataAsString:()=> 'print(1)'})})};
  ctx.Utilities.newBlob = () => ({});
  ctx.Utilities.zip = () => ({getBytes:()=>[1]});
  ctx.makeDomjudgeRequest = (url, options) => {
    if (url.endsWith('/problems')) return {success:true,json:url.includes('/two/') ? [{id:1}] : []};
    assert.match(url,/two\/submissions$/);
    assert.equal(JSON.parse(options.payload).problem_id, 1);
    return {success:true,json:{id:321}};
  };
  ctx.submitOneBenchmarkItem_('RUN-001',2);
  assert.equal(row[11],'321');
  return {...env, row, poll: () => ctx.pollOneBenchmarkVerdict_('RUN-001',2)};
}

test('saved contest and problem survive changed prompt, Meta and contest order', () => {
  const {ctx,properties,row,tabs,poll} = submitted();
  properties.DOMJUDGE_CONTEST_IDS = 'two,one';
  tabs.Meta.rows[1][1] = 999;
  ctx.getPrompt = () => 'changed';
  ctx.makeDomjudgeRequest = (url, opts) => {
    assert.match(url,/two\/judgements\?submission_id=321/);
    assert.equal(opts.followRedirects,false);
    return {success:true,json:[{submission_id:777,judgement_type_id:'WA'},
      {submission_id:'321',problem_id:1,contest_id:'two',judgement_type_id:'AC'}]};
  };
  poll();
  assert.equal(row[12],'AC');
  assert.equal(row[9],'VERDICT_READY');
});

for (const key of ['DOMJUDGE_BASE_URL','DOMJUDGE_CONTEST_IDS','missing receipt']) {
  test('stop without polling or losing submission on ' + key, () => {
    const {ctx,properties,row,tabs,poll} = submitted();
    if (key === 'missing receipt') row[tabs.BenchmarkResults.rows[0].indexOf('Judge Submission Receipt')] = '';
    else properties[key] = 'changed';
    let requests = 0;
    ctx.makeDomjudgeRequest = () => requests++;
    assert.throws(poll,/original/i);
    assert.equal(requests,0);
    assert.equal(row[9],'POLL_REVIEW_ERROR');
    assert.equal(row[11],'321');
    assert.ok(!row[12]);
  });
}

test('unrelated verdict cannot be saved', () => {
  const {ctx,row,poll} = submitted();
  ctx.makeDomjudgeRequest = () => ({success:true,json:[{submission_id:9,judgement_type_id:'WA'}]});
  assert.throws(poll,/original submission/);
  assert.ok(!row[12]);
});
