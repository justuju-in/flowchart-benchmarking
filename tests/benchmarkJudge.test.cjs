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
