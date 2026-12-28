const test=require('node:test'),assert=require('node:assert/strict'),vm=require('node:vm');const {benchmarkEnvironment}=require('./fixtures/benchmark.cjs');
test('dialog offers provider/model selections, hides arbitrary sampling, and sends exact settings',()=>{
 const {ctx,properties}=benchmarkEnvironment();let html='';ctx.HtmlService={createHtmlOutput:s=>{html=s;return {setWidth(){return this;},setHeight(){return this;}};}};ctx.SpreadsheetApp.getUi=()=>({showModalDialog(){}});
 properties.BENCHMARK_MODEL_OPTIONS=JSON.stringify({gemini:['gemini-test'],openai:['gpt-4.1','gpt-5-test']});ctx.showBenchmarkRunDialog();assert.doesNotMatch(html,/Sample size|id="sample"/);
 const elements={};for(const id of ['set','provider','model','reasoning','message']){let text='';elements[id]={value:id==='set'?'BenchmarkPilotV1':'',options:[],appendChild(o){this.options.push(o);if(this.options.length===1)this.value=o.value;},set textContent(v){text=v;this.options=[];this.value='';},get textContent(){return text;}};}
 let args;const run={withSuccessHandler(){return this;},withFailureHandler(){return this;},createConfiguredBenchmarkRun(...a){args=a;}};
 const browser=vm.createContext({document:{getElementById:id=>elements[id],createElement:()=>({}),querySelector:()=>({disabled:false})},google:{script:{run}}});
 vm.runInContext(html.match(/<script>([\s\S]*?)<\/script>/)[1],browser);
 assert.equal(elements.reasoning.value,'medium');elements.provider.value='openai';browser.models();assert.equal(elements.model.value,'gpt-4.1');assert.deepEqual(elements.reasoning.options.map(o=>o.value),['default']);
 elements.model.value='gpt-5-test';browser.reasoning();elements.reasoning.value='high';browser.start();assert.deepEqual(args,['BenchmarkPilotV1','gpt-5-test','high','all','openai']);
});
