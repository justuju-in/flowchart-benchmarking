/** Derived views are versioned snapshots; source data and previous views remain intact. */
function createBenchmarkView_(ss,base,rows) {
  let name=base,n=2;while(ss.getSheetByName(name))name=base+'_'+n++;
  const sheet=ss.insertSheet(name);
  const width=Math.max(...rows.map(row=>row.length));
  const padded=rows.map(row=>{const copy=row.map(value=>typeof value==='string'&&value.startsWith('=')?"'"+value:value);while(copy.length<width)copy.push('');return copy;});
  sheet.getRange(1,1,padded.length,width).setValues(padded);sheet.setFrozenRows(1);
  return sheet;
}

function buildBenchmarkGroupedRows_(values) {
  const headers=values[0]||[];
  const providerColumn=headers.indexOf('Provider');
  const hashColumn=headers.indexOf('Dataset Hash');
  const groups=new Map();
  for(const row of values.slice(1)){
    if(!row[0])continue;
    const provider=String(row[providerColumn]||(/^(gpt-|o\d)/i.test(String(row[7]))?'openai':'gemini'));
    const key=JSON.stringify([provider,row[7],row[8],row[1],row[hashColumn]||'legacy']);
    if(!groups.has(key))groups.set(key,{labels:JSON.parse(key),items:0,ac:0,wa:0,other:0,errors:0,pending:0,tokens:0,time:0,measured:0,cost:0,missing:0});
    const g=groups.get(key),v=normalizeBenchmarkVerdict_(row[12]);g.items++;
    if(row[9]==='VERDICT_READY'&&v){if(v==='AC')g.ac++;else if(v==='WA')g.wa++;else g.other++;}
    else if(/ERROR$/.test(String(row[9]))||row[9]==='ERROR')g.errors++;else g.pending++;
    g.tokens+=Number(row[15])||0;
    if(row[16]!==''&&row[16]!=null&&Number.isFinite(Number(row[16]))){g.time+=Number(row[16]);g.measured++;}
    if(row[18]===''||row[18]==null||!Number.isFinite(Number(row[18])))g.missing++;else g.cost+=Number(row[18]);
  }
  return [['Provider','Model','Reasoning','Dataset','Dataset Version','Items','AC','WA','Other Verdicts','Errors','Pending','Total Tokens','Average Response Time (ms)','Known Cost (USD)','Items Without Cost','Total Cost (USD)'],
    ...Array.from(groups.values()).map(g=>[...g.labels,g.items,g.ac,g.wa,g.other,g.errors,g.pending,g.tokens,g.measured?g.time/g.measured:'',Number(g.cost.toFixed(9)),g.missing,g.missing?'':Number(g.cost.toFixed(9))])];
}

function refreshBenchmarkDashboardSnapshot_() {
  const ss=SpreadsheetApp.openById(getBenchmarkSpreadsheetId_());
  const runs=ss.getSheetByName('BenchmarkRuns'),results=ss.getSheetByName('BenchmarkResults');
  if(!runs||!results)throw new Error('Benchmark run/result tabs are missing.');
  const summary=buildBenchmarkRunSummaryRows_(runs.getDataRange().getValues().slice(1),results.getDataRange().getValues().slice(1),new Date());
  const grouped=buildBenchmarkGroupedRows_(results.getDataRange().getValues());
  const rows=[['Benchmark Dashboard — '+new Date().toISOString()],[],['Run summaries'],BENCHMARK_RUN_SUMMARY_HEADERS.slice(),...summary,[],['Grouped results'],...grouped];
  const view=createBenchmarkView_(ss,'BenchmarkDashboard',rows);
  return view.getName()+' created with grouped results and average time. Previous snapshots were kept.';
}

function sanitizeBenchmarkError_(value) {
  return String(value||'').replace(/([?&](?:key|token|api_key)=)[^&\s]+/gi,'$1[redacted]')
    .replace(/Bearer\s+[^\s"']+/gi,'Bearer [redacted]').replace(/\bsk-[A-Za-z0-9_-]{10,}/g,'[redacted]');
}

function createBenchmarkErrorView() {
  const ss=SpreadsheetApp.openById(getBenchmarkSpreadsheetId_());
  const data=ss.getSheetByName('BenchmarkResults').getDataRange().getValues();
  const idColumn=data[0].indexOf('Item ID');
  const rows=[['Run ID','Item ID','Problem','Status','Error','Existing Submission ID','Code URL','Safe Next Action']];
  data.slice(1).filter(row=>/ERROR$/.test(String(row[9]))||row[9]==='ERROR'||!/^(QUEUED|GENERATING|PROCESSING|GENERATED|SUBMITTING|JUDGE_SUBMITTED|VERDICT_READY)$/.test(String(row[9]))).forEach(row=>{
    const action=row[11]?'Poll existing submission only':String(row[9])==='GENERATION_ERROR'?'Retry generation after cause is fixed':'Review DOMjudge first; named approval required before resubmitting';
    rows.push([row[0],row[idColumn]||(benchmarkFileId_(row[4])+'|'+benchmarkRunProblemCode_(row[3])),row[3],row[9],sanitizeBenchmarkError_(row[17]),row[11]||'',row[10]||'',action]);
  });
  return createBenchmarkView_(ss,'BenchmarkErrors',rows).getName()+' created. No item was retried.';
}

function retryBenchmarkItem(runId,itemId) {
  return withManualBenchmarkAction_(runId,()=>{
    const ss=SpreadsheetApp.openById(getBenchmarkSpreadsheetId_());
    const sheet=ss.getSheetByName('BenchmarkResults'),data=sheet.getDataRange().getValues(),headers=data[0];
    const index=headers.indexOf('Item ID');
    const matches=data.flatMap((r,i)=>i>0&&String(r[0])===String(runId)&&String(index<0?benchmarkFileId_(r[4])+'|'+benchmarkRunProblemCode_(r[3]):r[index])===String(itemId)?[{row:r,number:i+1}]:[]);
    if(matches.length!==1)throw new Error('Choose one exact Run ID and immutable Item ID.');
    const item=matches[0],row=item.row,status=String(row[9]);
    if(row[11]){
      if(status==='VERDICT_READY')return 'This existing submission already has a final verdict.';
      sheet.getRange(item.number,10).setValue('JUDGE_SUBMITTED');
      sheet.getRange(item.number,ensureEvaluationMetadataColumn_(sheet,'Poll Started At')).setValue(new Date());
      recordBenchmarkRetry_(ss,runId,itemId,status,'POLL_EXISTING',row[11],'','');
      return pollOneBenchmarkVerdict_(runId,item.number);
    }
    assertBenchmarkRunFresh_(ss,runId);
    if(status==='GENERATION_ERROR'&&!row[10]){
      sheet.getRange(item.number,10).setValue('QUEUED');
      recordBenchmarkRetry_(ss,runId,itemId,status,'RETRY_GENERATION','','','');
      return generateOneBenchmarkItem_(runId,item.number);
    }
    const reviewer=String(row[headers.indexOf('Reviewer')]||'').trim();
    const decision=String(row[headers.indexOf('Review Decision')]||'').trim().toUpperCase();
    const reason=String(row[headers.indexOf('Review Reason')]||'').trim();
    if(status!=='SUBMISSION_ERROR'||!row[10]||!reviewer||decision!=='APPROVE_RESUBMIT'||!reason)throw new Error('Ambiguous submission: inspect DOMjudge and record Reviewer, APPROVE_RESUBMIT and Review Reason before retrying.');
    sheet.getRange(item.number,10).setValue('GENERATED');
    recordBenchmarkRetry_(ss,runId,itemId,status,'APPROVED_RESUBMIT','',reviewer,reason);
    return submitOneBenchmarkItem_(runId,item.number);
  });
}

function recordBenchmarkRetry_(ss,runId,itemId,status,action,submission,reviewer,reason) {
  let sheet=ss.getSheetByName('BenchmarkRetryLog');
  if(!sheet){sheet=ss.insertSheet('BenchmarkRetryLog');sheet.appendRow(['Timestamp','Run ID','Item ID','Previous Status','Action','Submission ID','Reviewer','Reason']);sheet.setFrozenRows(1);}
  sheet.appendRow([new Date(),runId,itemId,status,action,submission,reviewer,reason]);
}

function promptBenchmarkRetry() {
  const ui=SpreadsheetApp.getUi(),run=ui.prompt('Safe retry','Enter Run ID:',ui.ButtonSet.OK_CANCEL);
  if(run.getSelectedButton()!==ui.Button.OK)return;
  const item=ui.prompt('Safe retry','Enter immutable Item ID from BenchmarkErrors:',ui.ButtonSet.OK_CANCEL);
  if(item.getSelectedButton()!==ui.Button.OK)return;
  ui.alert(retryBenchmarkItem(String(run.getResponseText()).trim(),String(item.getResponseText()).trim()));
}

function recordBenchmarkRuntimeIssue_(ss,runId,reason) {
  let sheet=ss.getSheetByName('BenchmarkRuntimeLog');
  if(!sheet){sheet=ss.insertSheet('BenchmarkRuntimeLog');sheet.appendRow(['Timestamp','Run ID','Action','Reason']);sheet.setFrozenRows(1);}
  sheet.appendRow([new Date(),runId,'AUTOMATION_PAUSED_FOR_REVIEW',sanitizeBenchmarkError_(reason)]);
}
