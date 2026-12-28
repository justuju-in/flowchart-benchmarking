const fs=require('node:fs'),vm=require('node:vm'),crypto=require('node:crypto');
function benchmarkEnvironment(){
 const tabs={};const properties={DOMJUDGE_BASE_URL:'https://judge.example/api/v4',DOMJUDGE_CONTEST_ID:'dj-2',DOMJUDGE_USERNAME:'test',DOMJUDGE_PASSWORD:'test',DOMJUDGE_PROBLEM_ID_FORMAT:'fcp',GEMINI_API_KEY:'test-key',OPENAI_API_KEY:'test-key',EVALUATION_SHEET:'EvaluationSubmissions',BENCHMARK_SET_A_POLICY:'40x5',BENCHMARK_SET_A_POLICY_APPROVER:'Fixture approver'};
 let nextId=1;
 const ss={getId:()=> 'test-workbook',getSheetByName:n=>tabs[n]||null,insertSheet:n=>tabs[n]=sheet(n,[]),getSheets:()=>Object.values(tabs),setActiveSheet:s=>{ss.active=s;},getActiveSheet:()=>ss.active};
 function sheet(name,rows){
  const value={rows,name,id:nextId++,capacity:1000,columns:60,getName:()=>name,getSheetId(){return this.id;},getParent:()=>ss,
   getLastRow(){return this.rows.length;},getLastColumn(){return Math.max(0,...this.rows.map(r=>r.length));},getMaxRows(){return this.capacity;},getMaxColumns(){return this.columns;},
   insertRowsAfter(_,n){this.capacity+=n;},insertColumnsAfter(_,n){this.columns+=n;},appendRow(row){this.rows.push(Array.from(row));},setFrozenRows(){},
   getDataRange(){return this.getRange(1,1,this.getLastRow(),this.getLastColumn());},
   getRange(r,c,h=1,w=1){const out={getValue:()=>value.rows[r-1]?.[c-1]??'',getValues:()=>Array.from({length:h},(_,i)=>Array.from({length:w},(_,j)=>value.rows[r-1+i]?.[c-1+j]??'')),
    setValue:v=>{value.rows[r-1]||=[];value.rows[r-1][c-1]=v;return out;},setRichTextValue:v=>{value.rows[r-1]||=[];value.rows[r-1][c-1]=v.getText();return out;},
    setValues:values=>{values.forEach((row,i)=>{value.rows[r-1+i]||=[];row.forEach((v,j)=>value.rows[r-1+i][c-1+j]=v);});return out;},
    getDisplayValues:()=>out.getValues().map(row=>row.map(String)),setNote:v=>{value.note=v;return out;},setFontWeight:()=>out,clearContent:()=>{for(let i=0;i<h;i++)for(let j=0;j<w;j++){value.rows[r-1+i]||=[];value.rows[r-1+i][c-1+j]='';}return out;}};return out;}
  };return value;
 }
 const ctx=vm.createContext({console,Date,PropertiesService:{getScriptProperties:()=>({getProperties:()=>properties,getProperty:k=>properties[k],setProperty:(k,v)=>properties[k]=v,deleteProperty:k=>delete properties[k]})},
 SpreadsheetApp:{openById:()=>ss,getActiveSpreadsheet:()=>ss,flush(){},newRichTextValue:()=>({setText(value){this.value=value;return this;},build(){return {getText:()=>this.value};}})},LockService:{getScriptLock:()=>({waitLock(){},tryLock:()=>true,releaseLock(){}})},
 Utilities:{DigestAlgorithm:{SHA_256:'sha256'},computeDigest:(_,s)=>Array.from(crypto.createHash('sha256').update(String(s)).digest()),base64Encode:b=>Buffer.from(b).toString('base64')}});
 for(const f of ['config.js','benchmarkSets.js','evaluationProvider.js','openaiService.js','benchmarkPricing.js','benchmarkDataset.js','benchmarkReview.js','benchmarkComparison.js','benchmarkViews.js','benchmarkAutomation.js','benchmarkRuns.js'])vm.runInContext(fs.readFileSync(f,'utf8'),ctx,{filename:f});
 ctx.getPrompt=()=> 'unchanged-test-prompt';ctx.getConfiguredDomjudge_=()=>ctx.getConfig();ctx.getDomjudgeProblemIdentifier_=code=>code;ctx.getDomjudgeContestForProblem_=()=> 'dj-2';
 const headers=['Source Sheet','Source Row','Submitted At','Problem ID','Flowchart URL','Baseline Submission ID','Baseline Verdict','Baseline Code URL','Selection Note'];
 tabs.BenchmarkSetA=sheet('BenchmarkSetA',[headers,...Array.from({length:200},(_,i)=>['Master',201+i,'time','FCP'+String(Math.floor(i/5)+1).padStart(3,'0'),'https://drive.google.com/open?id='+String(i+1).repeat(25),String(100+i),'AC','','reviewed'])]);
 tabs.BenchmarkSetB=sheet('BenchmarkSetB',tabs.BenchmarkSetA.rows.slice(0,9).map(r=>r.slice()));
 tabs.Meta=sheet('Meta',[['FCP','ID'],...Array.from({length:40},(_,i)=>['FCP'+String(i+1).padStart(3,'0'),i+1])]);
 tabs.BenchmarkRuns=sheet('BenchmarkRuns',[['Run ID','Set Name','Model','Reasoning Level','Status','Started At','Finished At','Sample Size']]);
 tabs.BenchmarkResults=sheet('BenchmarkResults',[['Runner ID','Set Name','Item Row','Problem ID','Flowchart URL','Baseline Submission ID','Baseline Verdict','Model','Reasoning Level','Status','Generated Code URL','DOMjudge Submission ID','New Verdict','Input Tokens','Output Tokens','Total Tokens','Response Time (ms)','Error','Estimated Cost (USD)']]);
 tabs.BenchmarkDatasetReview=sheet('BenchmarkDatasetReview',[['Set ID','File ID','FCP','Expected','Reviewer','Decision','Reason','Reviewed At'],...['BenchmarkSetA','BenchmarkSetB'].flatMap(name=>tabs[name].rows.slice(1).map(r=>[name,ctx.benchmarkFileId_(r[4]),r[3],'AC','Fixture reviewer','APPROVED','Fixture approval only','2026-01-01']))]);
 return {context:ctx,ctx,tabs,ss,properties,sheet:(name,rows)=>tabs[name]=sheet(name,rows)};
}
module.exports={benchmarkEnvironment};
