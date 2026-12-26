const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm');
function env(mime='image/png'){
 const props={OPENAI_API_KEY:'test-secret'};let sent;
 const cfg={openaiApiKeyProperty:'OPENAI_API_KEY',openaiModel:'gpt-4.1',geminiModel:'gemini-test',evaluationProvider:'openai'};
 const ctx=vm.createContext({getConfig:()=>cfg,PropertiesService:{getScriptProperties:()=>({getProperty:k=>props[k]})},
 DriveApp:{getFileById:()=>({getBlob:()=>({getContentType:()=>mime,getBytes:()=>[1,2]})})},Utilities:{base64Encode:()=> 'aW1hZ2U='},
 cleanCodeBlock:s=>s.replace(/^```(?:python)?\s*|\s*```$/g,'').trim(),
 UrlFetchApp:{fetch:(url,opts)=>{sent={url,...opts,json:JSON.parse(opts.payload)};if(ctx.network)throw new Error('test-secret');return {getResponseCode:()=>ctx.http||200,getContentText:()=>ctx.raw||JSON.stringify(ctx.reply)};}}});
 for(const f of ['openaiService.js','evaluationProvider.js'])vm.runInContext(fs.readFileSync(f,'utf8'),ctx);
 ctx.reply={status:'completed',model:'gpt-4.1',id:'response',output:[{type:'message',role:'assistant',status:'completed',content:[{type:'output_text',text:'```python\nprint(1)\n```'}]}],usage:{input_tokens:100,output_tokens:30,total_tokens:130,output_tokens_details:{reasoning_tokens:10}}};
 return {ctx,props,cfg,sent:()=>sent};
}
test('OpenAI sends PDF as input_file and keeps keys out of body and URL',()=>{
 const {ctx,sent}=env('application/pdf');const r=ctx.processOpenAIImageRequest('file','prompt',0,'gpt-4.1','default');
 assert.equal(r.content,'print(1)');assert.equal(sent().json.input[0].content[1].type,'input_file');
 assert.equal(sent().json.input[0].content[1].filename,'flowchart.pdf');assert.equal(sent().json.store,false);
 assert.equal(sent().json.temperature,undefined);assert.equal(sent().json.reasoning,undefined);
 assert.equal(JSON.stringify(sent().json).includes('test-secret'),false);assert.equal(sent().url.includes('test-secret'),false);
 assert.equal(r.metadata.outputTokens,30);assert.equal(r.metadata.billableOutputTokens,30);assert.equal(r.metadata.textTokenCount,20);
});
test('image input retains image type',()=>{const {ctx,sent}=env();ctx.processOpenAIImageRequest('file','prompt');assert.equal(sent().json.input[0].content[1].type,'input_image');});
test('reasoning is sent and recorded for supported selected models',()=>{const {ctx,sent}=env();const r=ctx.processOpenAIImageRequest('file','prompt',0,'gpt-5-test','high');assert.equal(sent().json.reasoning.effort,'high');assert.equal(r.metadata.reasoningLevel,'high');assert.equal(r.metadata.requestedModel,'gpt-5-test');});
test('unsupported reasoning fails before a paid request',()=>{const {ctx,sent}=env();assert.throws(()=>ctx.processOpenAIImageRequest('file','prompt',0,'gpt-4.1','high'),/not configured as supported/);assert.equal(sent(),undefined);});
test('verified model capability overrides are respected',()=>{const {ctx,props,sent}=env();props.OPENAI_MODEL_CAPABILITIES=JSON.stringify({'custom-model':['low']});ctx.processOpenAIImageRequest('file','prompt',0,'custom-model','low');assert.equal(sent().json.reasoning.effort,'low');});
for(const [name,mutate,pattern] of [
 ['incomplete',c=>c.reply.status='incomplete',/incomplete/],['failed',c=>c.reply.status='failed',/incomplete or failed/],
 ['refusal',c=>c.reply.output[0].content=[{type:'refusal',refusal:'no'}],/refused/],
 ['incomplete message',c=>c.reply.output[0].status='incomplete',/incomplete message/],
 ['no output',c=>c.reply.output=[],/no generated code/],['empty code',c=>c.reply.output[0].content[0].text='```python\n```',/empty code/],
 ['invalid JSON',c=>c.raw='{',/invalid JSON/],['rate limit',c=>{c.http=429;c.raw='test-secret';},/HTTP 429/],
 ['network',c=>c.network=true,/network request failed/]
])test(name+' is rejected without exposing secrets',()=>{const {ctx}=env();mutate(ctx);assert.throws(()=>ctx.processOpenAIImageRequest('file','prompt'),e=>pattern.test(e.message)&&!e.message.includes('test-secret'));});
test('duplicate legacy function load order cannot bypass provider dispatch',()=>{
 for(const files of [['archive/gemini.js','geminiService.js'],['geminiService.js','archive/gemini.js']]){
  const {ctx,sent}=env();for(const f of files)vm.runInContext(fs.readFileSync(f,'utf8'),ctx);
  assert.equal(ctx.processGeminiImageRequest('file','prompt',0).content,'print(1)');assert.match(sent().url,/api.openai.com/);
 }
});
