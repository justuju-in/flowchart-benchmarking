const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const vm = require('node:vm');
const headers = ['Timestamp','Email Address','Problem Number','Upload your Flowchart','Status','Code File URL','Model Used','Submission ID','Submission Status','Verdict'];
function env(routes = []) {
  const properties = {EVALUATION_SHEET:'EvaluationSubmissions'};
  const ctx = vm.createContext({console:{log(){},error(){}}, PropertiesService:{getScriptProperties:()=>({getProperties:()=>properties,getProperty:k=>properties[k],setProperty:(k,v)=>{properties[k]=v;}})}});
  ['config.js','geminiConfig.js','formSubmissionProcess.js','evaluationRouting.js','sheetUtils.js'].forEach(f=>vm.runInContext(fs.readFileSync(f,'utf8'),ctx));
  const makeBook = id => ({getId:()=>id,sheets:[],getSheetByName(name){return this.sheets.find(s=>s.getName()===name)||null;},getSheets(){return this.sheets;}});
  const source = makeBook('source'), external = makeBook('external');
  function sheet(book,name,id,rows) {
    const out = {getName:()=>name,getSheetId:()=>id,getParent:()=>book,getLastRow:()=>rows.length,getLastColumn:()=>rows[0]?.length||0,
      getDataRange:()=>({getValues:()=>rows,getDisplayValues:()=>rows}),
      appendRow:r=>rows.push(Array.from(r)),getRange:(r,c,n=1,m=1)=>({getRow:()=>r,getSheet:()=>out,getValues:()=>rows.slice(r-1,r-1+n).map(v=>v.slice(c-1,c-1+m)),getDisplayValues:()=>rows.slice(r-1,r-1+n).map(v=>v.slice(c-1,c-1+m)),setValue:v=>{while(rows.length<r)rows.push([]);rows[r-1][c-1]=v;},setNote:v=>{out.note=v;},setFontWeight(){}}),rows};
    book.sheets.push(out);return out;
  }
  const shared=sheet(source,'EvaluationSubmissions',1,[headers.slice()]);
  const personal=sheet(source,'Reviewer Results',2,[headers.slice()]);
  const other=sheet(external,'External Results',3,[headers.slice()]);
  const config=sheet(source,'EvaluationDestinations',4,[['Email Address','Destination URL','Enabled','Last Error'],...routes]);
  ctx.SpreadsheetApp={getActiveSpreadsheet:()=>source,openById:id=>{if(id==='external')return external;throw new Error('Permission denied');},flush(){}};
  ctx.ScriptApp={getProjectTriggers:()=>[{getHandlerFunction:()=> 'runCopiedFormPipeline'}]};
  ctx.LockService={getScriptLock:()=>({waitLock(){},tryLock:()=>true,releaseLock(){ctx.released=true;}})};
  return {ctx,source,external,shared,personal,other,config,properties,sheet};
}
test('shared model is 3.8 Flash after initialization and in both result contexts',()=>{
  const {ctx,personal,source,properties}=env();ctx.initGeminiConfig();
  assert.equal(ctx.getConfig().geminiModel,'gemini-3.8-flash');
  ctx.EVALUATION_CONTEXT_={source,sheet:personal};
  assert.equal(ctx.getConfig().geminiModel,'gemini-3.8-flash');
  properties.GEMINI_MODEL='another-shared-model';
  assert.equal(ctx.getConfig().geminiModel,'another-shared-model');
});
test('unregistered users use common results; matching ignores email case',()=>{
  const {ctx,source,personal,shared}=env([['member@example.org','https://docs.google.com/spreadsheets/d/source/edit#gid=2','TRUE','']]);
  assert.equal(ctx.resolveEvaluationDestination_(source,' MEMBER@example.org '),personal);
  assert.equal(ctx.resolveEvaluationDestination_(source,'other@example.org'),shared);
});
test('registered link selects the exact tab in an external workbook',()=>{
  const {ctx,source,other}=env([['member@example.org','https://docs.google.com/spreadsheets/d/external/edit?gid=3','TRUE','']]);
  assert.equal(ctx.resolveEvaluationDestination_(source,'member@example.org'),other);
  ctx.EVALUATION_CONTEXT_={source,sheet:other};
  assert.equal(ctx.getOrCreateSheet('External Results',headers),other);
});
for(const [name,url,message] of [
  ['invalid URL','bad link',/tab link/],
  ['missing tab','https://docs.google.com/spreadsheets/d/source/edit#gid=999',/does not exist/],
  ['permission denied','https://docs.google.com/spreadsheets/d/blocked/edit#gid=3',/Permission denied/]
]) test(name+' records error without common-sheet fallback',()=>{
  const {ctx,source,shared,config}=env([['member@example.org',url,'TRUE','']]);
  assert.throws(()=>ctx.resolveEvaluationDestination_(source,'member@example.org'),message);
  assert.match(config.rows[1][3],message);assert.equal(shared.rows.length,1);
});
test('disabled registration uses the common destination',()=>{
  const {ctx,source,shared}=env([['member@example.org','bad link','FALSE','']]);
  assert.equal(ctx.resolveEvaluationDestination_(source,'member@example.org'),shared);
});
test('duplicate registrations are rejected instead of arbitrarily choosing one',()=>{
  const {ctx,source}=env([['member@example.org','one','TRUE',''],['MEMBER@example.org','two','TRUE','']]);
  assert.throws(()=>ctx.resolveEvaluationDestination_(source,'member@example.org'),/Duplicate destination/);
});
test('incompatible populated destination is preserved',()=>{
  const {ctx,source,personal}=env([['member@example.org','https://docs.google.com/spreadsheets/d/source/edit#gid=2','TRUE','']]);
  personal.rows[0]=['User data'];const before=JSON.stringify(personal.rows);
  assert.throws(()=>ctx.resolveEvaluationDestination_(source,'member@example.org'),/incompatible/);
  assert.equal(JSON.stringify(personal.rows),before);
});
test('form trigger deduplicates repeated delivery and preserves other ledger rows',()=>{
  const {ctx,source,personal,shared}=env([['member@example.org','https://docs.google.com/spreadsheets/d/source/edit#gid=2','TRUE','']]);
  let email='member@example.org';ctx.extractFormSubmissionEventData_=()=>({email,timestamp:'today',problemCode:'FCP002',flowchartUrl:'photo'});
  ctx.processFormSubmission({range:{},source});ctx.processFormSubmission({range:{},source});
  email='other@example.org';ctx.processFormSubmission({range:{},source});
  assert.equal(personal.rows.length,2);assert.equal(shared.rows.length,2);
  assert.equal(personal.rows[1][4],'NEW');
});
test('failed route is noted on the original form response and not added elsewhere',()=>{
  const {ctx,source,shared,personal}=env([['member@example.org','broken','TRUE','']]);
  ctx.extractFormSubmissionEventData_=()=>({email:'member@example.org'});
  const range={getSheet:()=>({getRange:()=>({setNote:v=>{ctx.note=v;}})}),getRow:()=>10};
  assert.throws(()=>ctx.processFormSubmission({range,source}),/tab link/);
  assert.match(ctx.note,/Evaluation error/);assert.equal(shared.rows.length,1);assert.equal(personal.rows.length,1);
});
test('pipeline processes distinct destinations once and restores state after failure',()=>{
  const {ctx,personal,other}=env([['a@example.org','https://docs.google.com/spreadsheets/d/source/edit#gid=2','TRUE',''],['b@example.org','https://docs.google.com/spreadsheets/d/source/edit#gid=2','TRUE',''],['c@example.org','https://docs.google.com/spreadsheets/d/external/edit#gid=3','TRUE','']]);
  const visited=[];ctx.processGeminiIndividually=()=>{visited.push(ctx.getConfig().masterSheet);if(ctx.EVALUATION_CONTEXT_.sheet===personal)throw new Error('generation failed');};
  ctx.triggerDomJudgeProcessing=()=>{};ctx.triggerVerdictPolling=()=>{};
  assert.throws(()=>ctx.runEvaluationPipeline(),/generation failed/);
  assert.deepEqual(visited,['EvaluationSubmissions','Reviewer Results','External Results']);
  assert.equal(ctx.EVALUATION_CONTEXT_,null);assert.equal(ctx.released,true);
});
test('common-row guard never processes a registered user in the wrong destination',()=>{
  const {ctx,shared,personal}=env([['member@example.org','https://docs.google.com/spreadsheets/d/source/edit#gid=2','TRUE','']]);
  assert.equal(ctx.isEvaluationDestinationRow_(shared,['','member@example.org']),false);
  assert.equal(ctx.isEvaluationDestinationRow_(personal,['','member@example.org']),true);
  assert.equal(ctx.isEvaluationDestinationRow_(shared,['','other@example.org']),true);
});

test('form setup replaces obsolete named timers once and preserves unrelated triggers',()=>{
  const {ctx}=env();const removed=[],created=[];
  let triggers=['runMemberEvaluationPipeline','someOtherTimer'].map(name=>({getHandlerFunction:()=>name}));
  ctx.ScriptApp={getProjectTriggers:()=>triggers,deleteTrigger:t=>{removed.push(t.getHandlerFunction());triggers=triggers.filter(x=>x!==t);},newTrigger:name=>({timeBased:()=>({everyMinutes:n=>({create:()=>{created.push([name,n]);triggers.push({getHandlerFunction:()=>name});}})})})};
  ctx.ensureEvaluationPipelineTrigger_();ctx.ensureEvaluationPipelineTrigger_();
  assert.deepEqual(removed,['runMemberEvaluationPipeline']);assert.deepEqual(created,[['runEvaluationPipeline',5]]);
});

test('busy processing lock defers form delivery without creating a duplicate',()=>{
 const {ctx,source,shared}=env();let noted=false;
 ctx.LockService={getScriptLock:()=>({tryLock:()=>false})};
 const range={getSheet:()=>({getRange:()=>({setNote:()=>{noted=true;}})}),getRow:()=>2};
 assert.match(ctx.processFormSubmission({range,source}),/waiting for automatic recovery/);
 assert.equal(shared.rows.length,1);assert.equal(noted,true);
});
test('missed responses after the last known evaluation are recovered once in the configured destination',()=>{
 const {ctx,source,shared,personal,properties,sheet}=env([['member@example.org','https://docs.google.com/spreadsheets/d/source/edit#gid=2','TRUE','']]);
 const known=['earlier','someone@example.org','FCP002 Print User Input','https://drive.google.com/open?id=known'];
 const pending=['later','member@example.org','FCP010 Max','https://drive.google.com/open?id=missing'];
 sheet(source,'Form Responses 4',5,[['Timestamp','Email Address','Problem Number','Upload your Flowchart'],known,pending]);
 shared.rows.push([...known,'VERDICT_READY']);
 assert.equal(ctx.reconcileEvaluationFormResponses_(source,[shared,personal]),1);
 assert.equal(personal.rows[1][2],'FCP010 Max');assert.equal(personal.rows[1][4],'NEW');
 assert.equal(properties.EVALUATION_RESPONSE_CURSOR,'3');
 assert.equal(ctx.reconcileEvaluationFormResponses_(source,[shared,personal]),0);
 assert.equal(personal.rows.length,2);assert.equal(shared.rows[1][4],'VERDICT_READY');
});
test('failed recovery keeps the cursor before the affected response and never falls back',()=>{
 const {ctx,source,shared,personal,properties,sheet}=env([['member@example.org','broken','TRUE','']]);
 properties.EVALUATION_RESPONSE_CURSOR='1';
 sheet(source,'Form Responses 4',5,[['Timestamp','Email Address','Problem Number','Upload your Flowchart'],['later','member@example.org','FCP010 Max','https://drive.google.com/open?id=missing']]);
 assert.throws(()=>ctx.reconcileEvaluationFormResponses_(source,[shared,personal]),/tab link/);
 assert.equal(properties.EVALUATION_RESPONSE_CURSOR,'1');assert.equal(shared.rows.length,1);assert.equal(personal.rows.length,1);
});

test('legacy form-model configuration is preserved and the shared model setting takes precedence', () => {
  const {ctx,source,personal,properties}=env();
  properties.FORM_EVALUATION_GEMINI_MODEL='legacy-flash';
  assert.equal(ctx.getConfig().geminiModel,'legacy-flash');
  assert.equal(ctx.getConfig().IsBatchMode,false);
  ctx.EVALUATION_CONTEXT_={source,sheet:personal};
  assert.equal(ctx.getConfig().geminiModel,'legacy-flash');
  properties.GEMINI_MODEL='shared-flash';
  assert.equal(ctx.getConfig().geminiModel,'shared-flash');
  ctx.EVALUATION_CONTEXT_=null;
  assert.equal(ctx.getConfig().geminiModel,'shared-flash');
});
