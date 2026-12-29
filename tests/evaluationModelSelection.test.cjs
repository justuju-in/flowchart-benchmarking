const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
function env(){
 const props={GEMINI_API_KEY:'gemini-fixture-key',OPENAI_API_KEY:'openai-fixture-key'},triggers=[],notices=[];let uuid=0;
 const cfg={evaluationProvider:'gemini',geminiModel:'gemini-test',openaiModel:'gpt-4.1',geminiApiKeyProperty:'GEMINI_API_KEY',openaiApiKeyProperty:'OPENAI_API_KEY',StatusColumnName:'Status',NewEntryStatus:'NEW',masterSheet:'Results'};
 const book={getId:()=> 'source',getSheetByName:()=>sheet,getSheets:()=>[sheet]};
 const headers=['Timestamp','Email Address','Problem Number','Upload your Flowchart','Status','Code File URL','Model Used','Submission ID','Submission Status','Verdict'];
 const original=['time','member@example.org','FCP002','https://drive.google.com/open?id='+'a'.repeat(25),'VERDICT_READY','old-code','gemini-test','old-sub','SUBMITTED','AC'];
 const rows=[headers.slice(),original.slice()];
 const sheet={moveColumns(range,destination){const old=range.getColumn()-1;rows.forEach(row=>{const cell=row.splice(old,1)[0]??'';row.splice(destination-1,0,cell);});},getName:()=> 'Results',getParent:()=>book,getSheetId:()=>1,getLastRow:()=>rows.length,getLastColumn:()=>rows[0].length,getMaxColumns:()=>100,getMaxRows:()=>1000,appendRow:r=>rows.push(Array.from(r)),getDataRange(){return this.getRange(1,1,rows.length,rows[0].length);},
 getRange(r,c,h=1,w=1){const range={getRow:()=>r,getColumn:()=>c,getNumRows:()=>h,getNumColumns:()=>w,getSheet:()=>sheet,getValues:()=>Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>rows[r-1+i]?.[c-1+j]??'')),getDisplayValues(){return this.getValues();},setValue(v){rows[r-1]||=[];rows[r-1][c-1]=v;return this;},setValues(values){values.forEach((row,i)=>{rows[r-1+i]||=[];row.forEach((v,j)=>rows[r-1+i][c-1+j]=v);});return this;},setNote(v){notices.push(v);return this;},setDataValidation(rule){range.rule=rule;sheet.lastRule=rule;return this;},clearDataValidations(){sheet.lastRule=null;return this;}};return range;}};
 const context=vm.createContext({console,Date,EVALUATION_CONTEXT_:null,getConfig:()=>cfg,PropertiesService:{getScriptProperties:()=>({getProperties:()=>props,getProperty:k=>props[k],setProperty:(k,v)=>{props[k]=v;}})},
 SpreadsheetApp:{getActiveSpreadsheet:()=>book,openById:id=>{assert.equal(id,'source');return book;},flush(){},newDataValidation:()=>({requireValueInList(values){this.values=values;return this;},setAllowInvalid(v){this.allowInvalid=v;return this;},build(){return this;}})},
 Utilities:{getUuid:()=> 'request-'+(++uuid)},ScriptApp:{EventType:{ON_EDIT:'edit'},getProjectTriggers:()=>triggers,newTrigger:handler=>({forSpreadsheet(id){this.id=id;return this;},onEdit(){return this;},create(){const id=this.id;triggers.push({getHandlerFunction:()=>handler,getEventType:()=> 'edit',getTriggerSourceId:()=>id});}})},
 LockService:{getScriptLock:()=>({tryLock:()=> !context.busy,releaseLock(){}})},getEvaluationRoutes_:()=>[],parseEvaluationDestinationUrl_:()=>({spreadsheetId:'source'}),
 isCopiedFormSubmission_:()=>true,getCopiedFormSubmissionKeys_:()=>({}),getColumnIndexByName:(s,n)=>rows[0].indexOf(n)+1});
 for(const f of ['evaluationProvider.js','evaluationErrors.js','evaluationModelSelection.js','formSubmissionProcess.js'])vm.runInContext(fs.readFileSync(f,'utf8'),context,{filename:f});
 context.recordEvaluationItemError_=(s,n,message)=>{s.getRange(n,context.ensureEvaluationMetadataColumn_(s,'Status')).setValue('ERROR');s.getRange(n,context.ensureEvaluationMetadataColumn_(s,'Error Message')).setValue(context.sanitizeEvaluationError_(message));};
 const col=n=>rows[0].indexOf(n),read=(r,n)=>rows[r-1][col(n)],write=(r,n,v)=>sheet.getRange(r,context.ensureEvaluationMetadataColumn_(sheet,n)).setValue(v);
 return {ctx:context,cfg,props,book,sheet,rows,triggers,notices,col,read,write,original};
}

test('dropdown lists only configured-key providers and never returns secret values',()=>{
 const {ctx,props}=env();delete props.OPENAI_API_KEY;
 let options=ctx.getAvailableEvaluationModels_();assert.equal(options.length,1);assert.equal(options[0].provider,'gemini');assert.doesNotMatch(JSON.stringify(options),/fixture-key/);
 props.OPENAI_API_KEY='present';props.BENCHMARK_MODEL_OPTIONS=JSON.stringify({gemini:['gemini-test','gemini-test'],openai:['gpt-4.1','gpt-other']});
 options=ctx.getAvailableEvaluationModels_();assert.equal(options.length,3);assert.deepEqual(Array.from(options,o=>o.label),['Gemini | gemini-test','OpenAI | gpt-4.1','OpenAI | gpt-other']);
 delete props.GEMINI_API_KEY;delete props.OPENAI_API_KEY;assert.equal(ctx.getAvailableEvaluationModels_().length,0);
});
for(const [provider,model,status] of [['openai','gpt-4.1','ERROR'],['gemini','gemini-test','VERDICT_READY']]){
 test('worker records one explicit same-model rerun for '+provider,()=>{
   const {ctx,book,sheet,read,write,rows}=env();
   ctx.ensureEvaluationModelSelectionColumns_(sheet);
   const label=(provider==='openai'?'OpenAI':'Gemini')+' | '+model;
   const command='Run again — '+label;
   write(2,'Status',status);
   write(2,'Model Used',status==='ERROR'?'':model);
   write(2,'Requested Provider',provider);
   write(2,'Requested Model',model);
   write(2,'Last Model Choice',label);
   write(2,'Choose Model',command);
   ctx.collectEvaluationModelChoices_(book,sheet);
   assert.ok(sheet.lastRule.values.includes(command));
   assert.equal(read(2,'Choose Model'),label);
   assert.equal(read(2,'Status'),status);
   assert.equal(read(3,'Requested Provider'),provider);
   assert.equal(read(3,'Requested Model'),model);
   assert.equal(read(3,'Status'),'NEW');
   assert.equal(ctx.queueEvaluationModelChoice_(book,sheet,2,command),null);
   ctx.collectEvaluationModelChoices_(book,sheet);
   assert.equal(rows.length,3);
 });
}
test('invalid model configuration cannot expose a key as a choice',()=>{
 const {ctx,props}=env();props.BENCHMARK_MODEL_OPTIONS=JSON.stringify({openai:['sk-project-secret-shaped-value']});assert.throws(()=>ctx.getAvailableEvaluationModels_(),/invalid/);
 props.BENCHMARK_MODEL_OPTIONS='{';assert.throws(()=>ctx.getAvailableEvaluationModels_(),/valid JSON/);
});
test('a normal Form row waits for a model without generating or changing shared defaults',()=>{
 const {ctx,book,sheet,rows,read,cfg}=env();ctx.appendEvaluationFormRow_(book,sheet,{timestamp:'new-time',email:'member@example.org',problemCode:'FCP002',flowchartUrl:'photo'});
 assert.equal(read(3,'Status'),'AWAITING_MODEL');assert.equal(read(3,'Requested Provider'),'');assert.equal(read(3,'Code File URL'),'');assert.equal(cfg.evaluationProvider,'gemini');assert.equal(read(2,'Code File URL'),'old-code');assert.equal(sheet.lastRule.allowInvalid,false);
});
test('no-key Form entry has a visible error instead of waiting indefinitely',()=>{
 const {ctx,props,book,sheet,read}=env();delete props.GEMINI_API_KEY;delete props.OPENAI_API_KEY;
 ctx.appendEvaluationFormRow_(book,sheet,{timestamp:'new',email:'member@example.org',problemCode:'FCP002',flowchartUrl:'photo'});
 assert.equal(read(3,'Status'),'ERROR');assert.match(read(3,'Error Message'),/No configured/);assert.equal(sheet.lastRule,null);
});
test('selecting a model fills the pending row automatically and pins the exact provider/model',()=>{
 const {ctx,book,sheet,read,rows}=env();ctx.appendEvaluationFormRow_(book,sheet,{timestamp:'new',email:'member@example.org',problemCode:'FCP002',flowchartUrl:'photo'});
 const job=ctx.queueEvaluationModelChoice_(book,sheet,3,'OpenAI | gpt-4.1');
 assert.equal(job.row,3);assert.equal(rows.length,3);assert.equal(read(3,'Status'),'NEW');assert.equal(read(3,'Requested Provider'),'openai');assert.equal(read(3,'Requested Model'),'gpt-4.1');assert.equal(read(3,'Requested Reasoning'),'default');assert.ok(read(3,'Evaluation Request ID'));
 assert.equal(ctx.queueEvaluationModelChoice_(book,sheet,3,'OpenAI | gpt-4.1'),null);
});
test('another model on a finished row creates a separate result and preserves every old result value',()=>{
 const {ctx,book,sheet,rows,read,original}=env();const job=ctx.queueEvaluationModelChoice_(book,sheet,2,'OpenAI | gpt-4.1');
 assert.equal(job.row,3);assert.deepEqual(rows[1].filter((_,i)=>i!==4).slice(0,10),original);assert.equal(read(3,'Code File URL'),'');assert.equal(read(3,'Submission ID'),'');assert.equal(read(3,'Verdict'),'');assert.equal(read(3,'Baseline Submission ID'),'old-sub');assert.equal(read(3,'Baseline Code URL'),'old-code');assert.equal(rows[2][3],original[3]);
 assert.equal(read(2,'Choose Model'),'Gemini | gemini-test');assert.equal(read(2,'Last Model Choice'),'Gemini | gemini-test');assert.equal(read(3,'Choose Model'),'OpenAI | gpt-4.1');
 // Delayed delivery, with no new edit to the restored dropdown.
 assert.equal(ctx.queueEvaluationModelChoice_(book,sheet,2,'OpenAI | gpt-4.1'),null);assert.equal(rows.length,3);assert.equal(read(2,'Choose Model'),'Gemini | gemini-test');assert.equal(read(2,'Code File URL'),'old-code');assert.equal(read(2,'Verdict'),'AC');
});
test('unavailable selections and unrelated Form inputs are rejected before any generation',()=>{
 const {ctx,props,book,sheet}=env();delete props.OPENAI_API_KEY;assert.throws(()=>ctx.queueEvaluationModelChoice_(book,sheet,2,'OpenAI | gpt-4.1'),/unavailable/);
 ctx.isCopiedFormSubmission_=()=>false;assert.throws(()=>ctx.queueEvaluationModelChoice_(book,sheet,2,'Gemini | gemini-test'),/registered/);
});
test('selection during processing cannot overwrite its pinned model',()=>{
 const {ctx,book,sheet,write,read}=env();ctx.ensureEvaluationModelSelectionColumns_(sheet);write(2,'Status','GENERATING');write(2,'Requested Provider','gemini');assert.throws(()=>ctx.queueEvaluationModelChoice_(book,sheet,2,'OpenAI | gpt-4.1'),/already processing/);assert.equal(read(2,'Requested Provider'),'gemini');
});
test('automatic on-edit installation is idempotent',()=>{
 const {ctx,book,triggers,props}=env();ctx.ensureEvaluationModelSelectionTrigger_(book);ctx.ensureEvaluationModelSelectionTrigger_(book);assert.equal(triggers.length,1);assert.equal(props.EVALUATION_MODEL_SOURCE_SPREADSHEET_ID,'source');
});
test('dropdown edit automatically generates, submits and polls exactly the chosen new request',()=>{
 const {ctx,props,sheet,rows,read,write,col}=env();ctx.ensureEvaluationModelSelectionColumns_(sheet);props.EVALUATION_MODEL_SOURCE_SPREADSHEET_ID='source';let generated=0,submitted=0,polled=0;
 ctx.processFlowchartWithGemini=(s,data,i)=>{generated++;assert.equal(data[i][col('Requested Provider')],'openai');assert.equal(data[i][col('Requested Model')],'gpt-4.1');write(i+1,'Status','GEMINI_DONE');write(i+1,'Code File URL','new-code');return true;};
 ctx.submitCodeToDomJudge=(s,data,i)=>{submitted++;write(i+1,'Submission ID','new-sub');write(i+1,'Status','JUDGE_SUBMITTED');return true;};
 ctx.pollVerdictForSubmission=(s,data,i)=>{polled++;write(i+1,'Verdict','AC');write(i+1,'Status','VERDICT_READY');return true;};
 const event={range:sheet.getRange(2,col('Choose Model')+1),value:'OpenAI | gpt-4.1'};ctx.onEvaluationModelSelected(event);ctx.onEvaluationModelSelected(event);
 assert.equal(rows.length,3);assert.equal(generated,1);assert.equal(submitted,1);assert.equal(polled,1);assert.equal(read(3,'Status'),'VERDICT_READY');assert.equal(read(3,'Submission ID'),'new-sub');assert.ok(read(3,'Evaluation Finished At'));
});
test('failed key yields visible ERROR and does not call the judge or a different provider',()=>{
 const {ctx,book,sheet,read}=env();const job=ctx.queueEvaluationModelChoice_(book,sheet,2,'OpenAI | gpt-4.1');let submits=0;
 ctx.processFlowchartWithGemini=()=>{throw new Error(ctx.evaluationProviderHttpError_('openai',401,JSON.stringify({error:{code:'invalid_api_key',message:'openai-fixture-key'}})));};ctx.submitCodeToDomJudge=()=>{submits++;};
 ctx.runSelectedEvaluationRow_(book,sheet,job.row);assert.equal(read(3,'Status'),'ERROR');assert.match(read(3,'Error Message'),/API key is invalid or expired/);assert.doesNotMatch(read(3,'Error Message'),/fixture-key/);assert.equal(submits,0);assert.equal(read(3,'Submission ID'),'');
});
test('pending judge verdict retains its ID and does not pretend evaluation finished',()=>{
 const {ctx,book,sheet,read,write}=env();const job=ctx.queueEvaluationModelChoice_(book,sheet,2,'OpenAI | gpt-4.1');ctx.processFlowchartWithGemini=()=>{write(3,'Status','GEMINI_DONE');write(3,'Code File URL','code');return true;};ctx.submitCodeToDomJudge=()=>{write(3,'Status','JUDGE_SUBMITTED');write(3,'Submission ID','pending-id');return true;};ctx.pollVerdictForSubmission=()=>false;
 ctx.runSelectedEvaluationRow_(book,sheet,job.row);assert.equal(read(3,'Status'),'JUDGE_SUBMITTED');assert.equal(read(3,'Submission ID'),'pending-id');assert.equal(read(3,'Evaluation Finished At'),'');
});
test('interrupted selected generation is terminally recorded instead of silently requesting again',()=>{
 const {ctx,book,sheet,read,write}=env();ctx.queueEvaluationModelChoice_(book,sheet,2,'OpenAI | gpt-4.1');write(3,'Status','GENERATING');write(3,'Evaluation Started At',new Date(Date.now()-11*60*1000));ctx.collectEvaluationModelChoices_(book,sheet);assert.equal(read(3,'Status'),'ERROR');assert.match(read(3,'Error Message'),/interrupted or timed out/);
});
for(const [status,body,expected] of [
 [401,{},/invalid or expired/],[400,{error:{status:'INVALID_ARGUMENT',message:'API key not valid'}},/invalid or expired/],
 [403,{},/no permission/],[429,{error:{code:'insufficient_quota'}},/credit or quota/],[429,{},/Rate limit/],[404,{},/unavailable/],[503,{},/temporarily unavailable/],[400,{},/rejected/]
])test('provider HTTP '+status+' has a clear safe category '+String(expected),()=>{
 const {ctx}=env();const message=ctx.evaluationProviderHttpError_('openai',status,JSON.stringify(body));assert.match(message,expected);assert.match(message,/No other provider/);
});

test('busy edit is collected by the automatic worker without duplicate requests',()=>{
 const {ctx,book,sheet,props,write,read,col,rows}=env();ctx.ensureEvaluationModelSelectionColumns_(sheet);props.EVALUATION_MODEL_SOURCE_SPREADSHEET_ID='source';ctx.busy=true;write(2,'Choose Model','OpenAI | gpt-4.1');
 ctx.onEvaluationModelSelected({range:sheet.getRange(2,col('Choose Model')+1),value:'OpenAI | gpt-4.1'});assert.equal(rows.length,2);ctx.busy=false;ctx.collectEvaluationModelChoices_(book,sheet);ctx.collectEvaluationModelChoices_(book,sheet);assert.equal(rows.length,3);assert.equal(read(3,'Status'),'NEW');assert.equal(read(3,'Requested Provider'),'openai');
});
test('explicitly clearing a failed choice enables a separate retry without replacing evidence',()=>{
 const {ctx,book,sheet,props,write,read,col,rows}=env();ctx.ensureEvaluationModelSelectionColumns_(sheet);props.EVALUATION_MODEL_SOURCE_SPREADSHEET_ID='source';write(2,'Status','ERROR');write(2,'Last Model Choice','OpenAI | gpt-4.1');write(2,'Choose Model','');
 ctx.onEvaluationModelSelected({range:sheet.getRange(2,col('Choose Model')+1),oldValue:'OpenAI | gpt-4.1'});assert.equal(read(2,'Last Model Choice'),'');ctx.queueEvaluationModelChoice_(book,sheet,2,'OpenAI | gpt-4.1');assert.equal(rows.length,3);assert.equal(read(2,'Code File URL'),'old-code');assert.equal(read(2,'Submission ID'),'old-sub');assert.equal(read(3,'Status'),'NEW');
});
test('selected request with a saved judge ID never posts another submission',()=>{
 const {ctx,sheet,write,read,rows}=env();vm.runInContext(fs.readFileSync('domjudgeSubmissionProcess.js','utf8'),ctx);ctx.cfg=undefined;ctx.getConfig().SubmissionIdColumnName='Submission ID';ctx.getConfig().JudgeSubmittedStatus='JUDGE_SUBMITTED';write(2,'Evaluation Request ID','existing-request');ctx.setCellValueByColumnName=(s,r,n,v)=>write(r,n,v);let posts=0;ctx.submitCodeToDomJudgeLegacy_=()=>{posts++;return true;};assert.equal(ctx.submitCodeToDomJudge(sheet,rows,1),true);assert.equal(posts,0);assert.equal(read(2,'Submission ID'),'old-sub');
});

test('Choose Model is column E and shifting preserves historical fields and new row status',()=>{
 const {ctx,book,sheet,read,col,rows}=env();ctx.ensureEvaluationModelSelectionColumns_(sheet);assert.equal(col('Choose Model'),4);assert.equal(col('Status'),5);assert.equal(read(2,'Code File URL'),'old-code');assert.equal(read(2,'Submission ID'),'old-sub');assert.equal(read(2,'Verdict'),'AC');
 ctx.ensureEvaluationModelSelectionColumns_(sheet);assert.equal(col('Choose Model'),4);ctx.appendEvaluationFormRow_(book,sheet,{timestamp:'next',email:'member@example.org',problemCode:'FCP002',flowchartUrl:'photo'});assert.equal(read(3,'Choose Model'),'');assert.equal(read(3,'Status'),'AWAITING_MODEL');assert.equal(rows[2][3],'photo');
});
test('actual dropdown edits preserve the original model even with a stale label or failed comparison',()=>{
 const {ctx,book,sheet,props,write,read,col,rows}=env();
 ctx.ensureEvaluationModelSelectionColumns_(sheet);
 props.EVALUATION_MODEL_SOURCE_SPREADSHEET_ID='source';
 const gemini='Gemini | gemini-test',openai='OpenAI | gpt-4.1';
 write(2,'Requested Provider','gemini');
 write(2,'Requested Model','gemini-test');
 write(2,'Last Model Choice',openai);
 let attempts=0;
 ctx.processFlowchartWithGemini=()=>{attempts++;throw new Error('provider unavailable');};
 function select(row,value){
   const range=sheet.getRange(row,col('Choose Model')+1);
   range.setValue(value);
   ctx.onEvaluationModelSelected({range,value});
 }
 select(2,openai);
 assert.equal(read(3,'Status'),'ERROR');
 assert.equal(read(3,'Choose Model'),openai);
 assert.equal(read(2,'Choose Model'),gemini);
 assert.equal(read(2,'Last Model Choice'),gemini);
 select(2,openai);
 assert.equal(attempts,2);
 assert.equal(rows.length,4);
 // A fresh selection on the failed OpenAI row starts another Gemini attempt.
 select(3,gemini);
 assert.equal(read(3,'Choose Model'),openai);
 assert.equal(read(2,'Choose Model'),gemini);
 assert.equal(read(2,'Verdict'),'AC');
 assert.equal(read(2,'Submission ID'),'old-sub');
 assert.equal(read(2,'Code File URL'),'old-code');
 assert.equal(read(2,'Status'),'VERDICT_READY');
 assert.equal(attempts,3);
 assert.equal(rows.length,5);
 assert.equal(read(5,'Requested Provider'),'gemini');
});
