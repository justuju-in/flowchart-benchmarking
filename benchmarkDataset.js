/** Fixed dataset identity and run receipts. Source rows are never rewritten here. */
function benchmarkSha256_(value) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value))
    .map(b => ((b + 256) % 256).toString(16).padStart(2, '0')).join('');
}

function benchmarkFileId_(url) {
  const value = String(url || '').trim();
  if(!/^https:\/\/(?:drive|docs)\.google\.com\//i.test(value)) return '';
  const match = value.match(/[?&]id=([A-Za-z0-9_-]{20,})|\/d\/([A-Za-z0-9_-]{20,})/);
  return match ? match[1] || match[2] : '';
}

function normalizeBenchmarkVerdict_(value) {
  const normalized = String(value || '').trim().toUpperCase().replace(/[ -]+/g, '_');
  const aliases = {ACCEPTED:'AC',CORRECT:'AC',WRONG_ANSWER:'WA',RUNTIME_ERROR:'RTE',RUN_TIME_ERROR:'RTE',TIME_LIMIT_EXCEEDED:'TLE',COMPILATION_ERROR:'CE',COMPILE_ERROR:'CE',MEMORY_LIMIT_EXCEEDED:'MLE',OUTPUT_LIMIT_EXCEEDED:'OLE',PRESENTATION_ERROR:'PE'};
  return aliases[normalized] || normalized;
}

function buildBenchmarkDataset_(setName, values, metaValues) {
  const seen = new Set(), mappings = new Map(), problems = new Map();
  (metaValues || []).slice(1).forEach(row => {
    const code = String(row[0] || '').trim();
    if (!code || row[1] === '' || row[1] == null) return;
    if (mappings.has(code) && mappings.get(code) !== String(row[1])) throw new Error('Conflicting Meta mapping for ' + code);
    mappings.set(code, String(row[1]));
  });
  const items = (values || []).slice(1).filter(row => row.some(cell => cell !== '' && cell != null)).map((row, index) => {
    const code = benchmarkRunProblemCode_(row[3]);
    const file = benchmarkFileId_(row[4]);
    const baseline = normalizeBenchmarkVerdict_(row[6]);
    if (!code || !mappings.has(code)) throw new Error('Dataset row ' + (index + 2) + ': missing/invalid FCP code or Meta mapping.');
    if (!file) throw new Error('Dataset row ' + (index + 2) + ': missing/invalid Drive link.');
    if (row[5] === '' || row[5] == null || !['AC','WA','RTE','TLE','CE','MLE','OLE','PE'].includes(baseline)) throw new Error('Dataset row ' + (index + 2) + ': baseline submission/verdict needs review.');
    if (seen.has(file)) throw new Error('Duplicate flowchart File ID in dataset: ' + code);
    seen.add(file); problems.set(code, mappings.get(code));
    return {sourceRow:index + 2, sourceTab:String(row[0] || ''), originalSourceRow:String(row[1] || ''), code:code, fileId:file,
      url:String(row[4]), baselineSubmission:String(row[5]), baselineVerdict:baseline, issue:String(row[8] || ''), itemId:file + '|' + code};
  });
  if (!items.length) throw new Error('Dataset has no valid items.');
  const canonical = items.map(item => [item.fileId,item.code,item.baselineSubmission,item.baselineVerdict]).sort((a,b)=>JSON.stringify(a).localeCompare(JSON.stringify(b)));
  const mapping = Array.from(problems).sort((a,b)=>a[0].localeCompare(b[0]));
  return {setId:setName, items:items, hash:benchmarkSha256_(JSON.stringify(canonical)), mapping:mapping, mappingVersion:benchmarkSha256_(JSON.stringify(mapping))};
}

function benchmarkReceiptSheet_(ss) {
  const headers=['Run ID','Set ID','Dataset Hash','Item ID','Source Row','FCP Code','Flowchart File ID','Flowchart URL','Baseline Submission ID','Baseline Verdict','Source Tab','Original Source Row','Issue Reason','Expected Verdict','Review Approved By','Review Approved At','Review Approval Hash'];
  let sheet=ss.getSheetByName('BenchmarkRunItems');
  if (!sheet) {sheet=ss.insertSheet('BenchmarkRunItems');sheet.appendRow(headers);sheet.setFrozenRows(1);}
  const actual=sheet.getDataRange().getValues()[0];
  if (JSON.stringify(actual.slice(0,headers.length))!==JSON.stringify(headers)) throw new Error('BenchmarkRunItems has incompatible headers; existing data was preserved.');
  return sheet;
}

function benchmarkReviewRows_(ss) {
  const sheet=ss.getSheetByName('BenchmarkDatasetReview');
  return sheet ? sheet.getDataRange().getValues() : [];
}

function requireBenchmarkDatasetApproval_(ss, dataset) {
  if (dataset.setId === BENCHMARK_PILOT_TAB) return;
  const rows=benchmarkReviewRows_(ss),approved=new Map();
  rows.slice(1).forEach(row=>{
    if(String(row[5]).toUpperCase()!=='APPROVED')return;
    if(!['AC','WA','RTE','TLE','CE','MLE','OLE','PE'].includes(normalizeBenchmarkVerdict_(row[3]))||!row[4]||!row[6]||!row[7])return;
    const key=[row[0],row[1],row[2]].join('|');
    if(approved.has(key))throw new Error('Duplicate human-review approvals for one flowchart; reconcile them before freezing.');
    approved.set(key,row);
  });
  const missing=dataset.items.filter(item=>!approved.has(dataset.setId+'|'+item.fileId+'|'+item.code));
  if(missing.length)throw new Error(missing.length+' dataset items still need a named reviewer, expected verdict, reason and approval in BenchmarkDatasetReview. Use the fixed pilot for workflow testing.');
  const approvals=[];
  dataset.items.forEach(item=>{
    const row=approved.get(dataset.setId+'|'+item.fileId+'|'+item.code);
    item.expectedVerdict=normalizeBenchmarkVerdict_(row[3]);item.reviewedBy=String(row[4]);item.reviewedAt=String(row[7]);
    item.approvalHash=benchmarkSha256_(JSON.stringify([item.itemId,item.expectedVerdict,item.reviewedBy,item.reviewedAt,String(row[6])]));
    approvals.push([item.itemId,item.approvalHash]);
  });
  approvals.sort((a,b)=>a[0].localeCompare(b[0]));
  dataset.approvalVersion=benchmarkSha256_(JSON.stringify(approvals));
  dataset.hash=benchmarkSha256_(JSON.stringify([dataset.hash,dataset.approvalVersion]));
}

function buildBenchmarkRunPlan_(ss,setName,model,reasoning) {
  const source=ss.getSheetByName(setName),meta=ss.getSheetByName('Meta');
  if(!source||!meta)throw new Error('The dataset and Meta tabs are required.');
  const dataset=buildBenchmarkDataset_(setName,source.getDataRange().getValues(),meta.getDataRange().getValues());
  if(setName==='BenchmarkSetA') validateBenchmarkSetAPolicy_(dataset,PropertiesService.getScriptProperties().getProperty('BENCHMARK_SET_A_POLICY'));
  requireBenchmarkDatasetApproval_(ss,dataset);
  const provider=benchmarkProviderForModel_(model);
  if(provider==='openai')validateOpenAIReasoning_(model,reasoning);
  const cfg=getConfig();
  const prompt=getPrompt();
  return {dataset:dataset,provider:provider,model:model,reasoning:reasoning,prompt:prompt,
    promptVersion:String(cfg.promptVersion || ''),promptHash:benchmarkSha256_(prompt),
    contest:String(cfg.domjudgeContestIds || cfg.domjudgeContestId || ''),judgeURL:String(cfg.domjudgeApiUrl || ''),
    mappingFormat:String(cfg.domjudgeProblemIdFormat || '')};
}

function saveBenchmarkRunPlan_(ss,runs,rowNumber,runId,plan) {
  const fields={'Provider':plan.provider,'Set ID':plan.dataset.setId,'Dataset Hash':plan.dataset.hash,'Dataset Version':plan.dataset.hash,
    'Prompt Version':plan.promptVersion,'Prompt SHA256':plan.promptHash,'Prompt Text':plan.prompt,
    'Contest ID':plan.contest,'Judge Base URL':plan.judgeURL,'Mapping Version':plan.dataset.mappingVersion,'Mapping Format':plan.mappingFormat,
    'Mapping JSON':JSON.stringify(plan.dataset.mapping),'Review Approval Version':plan.dataset.approvalVersion || 'PILOT_WORKFLOW_ONLY'};
  Object.entries(fields).forEach(([name,value])=>setBenchmarkLiteralCell_(runs.getRange(rowNumber,ensureEvaluationMetadataColumn_(runs,name)),value));
  const receipt=benchmarkReceiptSheet_(ss);
  const rows=plan.dataset.items.map(item=>[runId,plan.dataset.setId,plan.dataset.hash,item.itemId,item.sourceRow,item.code,item.fileId,item.url,item.baselineSubmission,item.baselineVerdict,item.sourceTab,item.originalSourceRow,item.issue,item.expectedVerdict || '',item.reviewedBy || '',item.reviewedAt || '',item.approvalHash || '']);
  appendBenchmarkRows_(receipt,rows);
}

function getBenchmarkRunRecord_(ss,runId) {
  const sheet=ss.getSheetByName('BenchmarkRuns');
  const values=sheet.getDataRange().getValues();
  const index=values.findIndex((r,i)=>i>0&&String(r[0])===String(runId));
  if(index<1)throw new Error('Run ID not found.');
  const record={row:values[index],rowNumber:index+1,sheet:sheet,headers:values[0]};
  record.get=name=>{const i=record.headers.indexOf(name);return i<0?'':record.row[i];};
  return record;
}

function assertBenchmarkRunFresh_(ss,runId) {
  const record=getBenchmarkRunRecord_(ss,runId);
  for(const field of ['Dataset Hash','Prompt SHA256','Mapping Version','Mapping JSON']) if(!record.get(field))throw new Error('Legacy run lacks '+field+'. Preserve its existing results and create a new snapshotted run.');
  const cfg=getConfig();
  const mapping=JSON.parse(record.get('Mapping JSON'));
  const rows=ss.getSheetByName('Meta').getDataRange().getValues();
  const fresh=mapping.map(pair=>{const matches=rows.slice(1).filter(r=>String(r[0]).trim()===pair[0]);if(matches.length!==1)throw new Error('Meta mapping changed for '+pair[0]);return [pair[0],String(matches[0][1])];});
  if(benchmarkSha256_(JSON.stringify(fresh))!==record.get('Mapping Version'))throw new Error('Meta mapping drift detected; create a reviewed new run.');
  if(benchmarkSha256_(getPrompt())!==record.get('Prompt SHA256'))throw new Error('Generation prompt changed after run creation.');
  if(String(cfg.domjudgeContestIds||cfg.domjudgeContestId||'')!==String(record.get('Contest ID'))||String(cfg.domjudgeApiUrl||'')!==String(record.get('Judge Base URL'))||String(cfg.domjudgeProblemIdFormat||'')!==String(record.get('Mapping Format')))throw new Error('DOMjudge configuration drift detected; existing submission IDs were preserved.');
  return record;
}

/** Create review work without claiming any item has passed human review. */
function prepareBenchmarkDatasetReview() {
  return withBenchmarkLock_(()=>{
    const ss=SpreadsheetApp.openById(getBenchmarkSpreadsheetId_());
    let sheet=ss.getSheetByName('BenchmarkDatasetReview');
    if(!sheet){sheet=ss.insertSheet('BenchmarkDatasetReview');sheet.appendRow(['Set ID','Flowchart File ID','FCP Code','Expected Verdict','Reviewer','Decision','Reason','Reviewed At','Flowchart URL','Baseline Verdict','Source Tab','Source Row']);sheet.setFrozenRows(1);}
    const known=new Set(sheet.getDataRange().getValues().slice(1).map(r=>[r[0],r[1],r[2]].join('|')));
    let count=0;
    ['BenchmarkSetA','BenchmarkSetB'].forEach(name=>{const source=ss.getSheetByName(name);if(!source)return;source.getDataRange().getValues().slice(1).forEach(row=>{
      const id=benchmarkFileId_(row[4]),code=benchmarkRunProblemCode_(row[3]),key=[name,id,code].join('|');
      if(!id||!code||known.has(key))return;
      sheet.appendRow([name,id,code,'','','PENDING','','',row[4],row[6],row[0],row[1]]);known.add(key);count++;
    });});
    return count+' review rows added. No expected verdict or approval was invented.';
  });
}

function assertBenchmarkItemReceipt_(ss,record,item,headers) {
  if(String(item[7])!==String(record.row[2])||String(item[8])!==String(record.row[3]))throw new Error('Item model/reasoning drift detected.');
  const receipts=benchmarkReceiptSheet_(ss).getDataRange().getValues().slice(1).filter(r=>String(r[0])===String(record.row[0]));
  const file=benchmarkFileId_(item[4]),code=benchmarkRunProblemCode_(item[3]);
  const matches=receipts.filter(r=>String(r[6])===file&&String(r[5])===code);
  if(matches.length!==1)throw new Error('Item does not match its immutable run receipt.');
  for(const [name,expected] of [['Dataset Hash',record.get('Dataset Hash')],['Mapping Version',record.get('Mapping Version')],['Provider',record.get('Provider')]]){
    const column=headers.indexOf(name);if(column<0||String(item[column])!==String(expected))throw new Error('Item '+name+' receipt changed.');
  }
  return true;
}

/** Bounded bulk writes keep large receipts within Apps Script execution limits. */
function appendBenchmarkRows_(sheet,rows) {
  if(!rows.length)return;
  const first=sheet.getLastRow()+1,last=first+rows.length-1;
  if(last>sheet.getMaxRows())sheet.insertRowsAfter(sheet.getMaxRows(),last-sheet.getMaxRows());
  const width=Math.max(...rows.map(row=>row.length));
  if(width>sheet.getMaxColumns())sheet.insertColumnsAfter(sheet.getMaxColumns(),width-sheet.getMaxColumns());
  for(let offset=0;offset<rows.length;offset+=500){
    const block=rows.slice(offset,offset+500).map(row=>{const copy=row.map(value=>typeof value==='string'&&value.startsWith('=')?"'"+value:value);while(copy.length<width)copy.push('');return copy;});
    sheet.getRange(first+offset,1,block.length,width).setValues(block);
  }
}

/** Keep prompt/source text literal, including prompts that begin with '='. */
function setBenchmarkLiteralCell_(range,value) {
  if(typeof value==='string'&&value.startsWith('=')){
    range.setRichTextValue(SpreadsheetApp.newRichTextValue().setText(value).build());
  }else range.setValue(value);
}
