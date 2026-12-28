const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
function env(rows){const ctx=vm.createContext({});vm.runInContext(fs.readFileSync('benchmarkPricing.js','utf8'),ctx);return {ctx,ss:{getSheetByName:()=>({getDataRange:()=>({getValues:()=>rows})})}};}
const headers=['Model','Input USD per 1M','Output USD per 1M','Price verified date','Source URL'];
const source='https://example.org/approved-pricing';
test('OpenAI output including reasoning is charged exactly once',()=>{const {ctx,ss}=env([headers,['gpt-test',1,1,'2026-01-01',source]]);assert.equal(ctx.benchmarkPricingRecord_(ss,'gpt-test',{promptTokenCount:100,candidatesTokenCount:30,thoughtsTokenCount:10},'2026-12-26').cost,0.00013);});
test('Gemini output and separately billed thinking are both included',()=>{const {ctx,ss}=env([headers,['gemini-test',1,1,'2026-01-01',source]]);assert.equal(ctx.benchmarkPricingRecord_(ss,'gemini-test',{promptTokenCount:100,candidatesTokenCount:30,thoughtsTokenCount:10},'2026-12-26').cost,0.00014);});
for(const rate of ['',null,-1,'bad'])test('invalid/blank rate '+rate+' stays unknown',()=>{const {ctx,ss}=env([headers,['gpt-test',rate,1,'2026-01-01',source]]);assert.equal(ctx.benchmarkPricingRecord_(ss,'gpt-test',{promptTokenCount:100,candidatesTokenCount:30},'2026-12-26').cost,'');});
test('unknown token usage stays unknown and real zero remains zero',()=>{const {ctx,ss}=env([headers,['gpt-test',1,1,'2026-01-01',source]]);assert.equal(ctx.benchmarkPricingRecord_(ss,'gpt-test',{promptTokenCount:'',candidatesTokenCount:30},'2026-12-26').cost,'');assert.equal(ctx.benchmarkPricingRecord_(ss,'gpt-test',{promptTokenCount:0,candidatesTokenCount:0},'2026-12-26').cost,0);});
test('latest approved effective version selected by tier; future and unapproved prices ignored',()=>{const {ctx,ss}=env([[...headers,'Approved','Version','Pricing Tier'],['gpt-test',1,1,'2026-01-01',source,'TRUE','v1','standard'],['gpt-test',2,2,'2026-06-01',source,'TRUE','v2','standard'],['gpt-test',3,3,'2027-01-01',source,'TRUE','v3','standard'],['gpt-test',9,9,'2026-12-01',source,'FALSE','v4','standard']]);const out=ctx.benchmarkPricingRecord_(ss,'gpt-test',{promptTokenCount:100,candidatesTokenCount:30},'2026-12-26');assert.equal(out.cost,0.00026);assert.equal(out.snapshot.version,'v2');assert.equal(out.snapshot.source,source);});

function quote(day, input, ...ranges) {
  const {ctx,ss} = env([[...headers,'Expiry Date','Min Input Tokens','Max Input Tokens'],
    ...ranges.map(([end,min,max,price=1])=>['gpt-test',price,1,'2026-01-01',source,end,min,max])]);
  return ctx.benchmarkPricingRecord_(ss,'gpt-test',{promptTokenCount:input,candidatesTokenCount:0},day);
}
test('first and last valid days and both context endpoints are inclusive', () => {
  const range = ['2026-02-28',10,100];
  assert.equal(quote('2026-01-01',10,range).cost,0.00001);
  assert.equal(quote(new Date('2026-02-28T23:00Z'),100,range).cost,0.0001);
  for (const [day,input] of [['2025-12-31',10],['2026-03-01',100],['2026-02-01',9],['2026-02-01',101]]) {
    assert.equal(quote(day,input,range).cost,'');
  }
});
test('select adjacent input bands, reject overlapping matches and malformed bounds', () => {
  const a = ['',0,100], b = ['',101,'',2];
  assert.equal(quote('2026-01-01',101,a,b).cost,0.000202);
  assert.equal(quote('2026-01-01',100,a,b).snapshot.maxInputTokens,100);
  assert.match(quote('2026-01-01',100,a,['',100,200]).reason,/Ambiguous/);
  for (const range of [['2026-02-30',0,200],['bad',0,200],['',-1,200],['',110,100],['',0,'bad'],['',0,100.5]]) {
    assert.equal(quote('2026-01-01',100,range).cost,'');
  }
});
test('calendar dates use the sheet timezone for both usage and stored rates', () => {
  const {ctx,ss} = env([[...headers,'Expiry Date'],['gpt-test',1,1,'2026-01-01',source,'2026-01-01']]);
  ss.getSpreadsheetTimeZone = () => 'Asia/Kolkata';
  ctx.Utilities = {formatDate:(date,zone) => new Intl.DateTimeFormat('sv-SE',{timeZone:zone}).format(date)};
  const cost = time => ctx.benchmarkPricingRecord_(ss,'gpt-test',{promptTokenCount:1,candidatesTokenCount:0},new Date(time)).cost;
  assert.equal(cost('2026-01-01T18:29:59Z'),0.000001);
  assert.equal(cost('2026-01-01T18:30:00Z'),'');
});
