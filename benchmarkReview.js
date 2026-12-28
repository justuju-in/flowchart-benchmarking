/** Candidate intake is separate from approved fixed Set B; no automatic inclusion. */
function buildBenchmarkSetBCandidates_(source, values, referenceByFile) {
  const headers=(values[0]||[]).map(v=>String(v).trim().toLowerCase());
  const aliases={file:['flowchart','flowchart url','image_url','url'],problem:['fcp code','problem_id','problem id','f_id'],issue:['issue_reported','issue reason','review comment','june 16 comments','guideline violation comments','june 18 comments','wa analysis - wrong logic','details-of-guidelines-violation','flowchart to code','prod_run_fc_to_code','type of guidelines-violations','comments'],rca:['rca'],status:['debugging_status','debugging status'],comments:['debugging_comments','debugging comments']};
  const column=name=>{for(const alias of aliases[name]){const i=headers.indexOf(alias);if(i>=0)return i;}return -1;};
  for(const name of ['file','problem','issue'])if(column(name)<0)throw new Error(source.sheetName+' is missing a mapped '+name+' column.');
  const text=(row,name)=>column(name)<0?'':String(row[column(name)]||'').trim();
  // Boolean flags and verdict labels alone do not document a disputed case.
  const issueText=row=>aliases.issue.reduce((result,alias)=>{
    const i=headers.indexOf(alias),value=i<0?'':String(row[i]||'').trim();
    if(!value||/^(true|false|yes|no|y|n|ok|ac|wa|rte|tle|ce|mle|ole|pe)$/i.test(value))return result;
    return benchmarkAppendUniqueText_(result,alias+': '+value);
  },'');
  const candidates=new Map();
  values.slice(1).forEach((row,index)=>{
    const url=text(row,'file'),file=benchmarkFileId_(url),issue=issueText(row);
    if(!issue)return;
    if(!file||!issue)throw new Error(source.sheetName+' row '+(index+2)+' needs a valid file URL and documented issue.');
    const directCode=benchmarkRunProblemCode_(text(row,'problem')),referenceCode=String((referenceByFile||{})[file]||'');
    if(directCode&&referenceCode&&directCode!==referenceCode)throw new Error(source.sheetName+' row '+(index+2)+' conflicts with its verified file mapping.');
    const code=directCode||referenceCode;
    if(!code)throw new Error(source.sheetName+' row '+(index+2)+' has no verified FCP mapping.');
    const key=file+'|'+code;
    const candidate={sourceSpreadsheet:source.spreadsheetId,sourceTab:source.sheetName,sourceRow:index+2,code:code,url:url,file:file,issue:issue,rca:text(row,'rca'),debuggingStatus:text(row,'status'),comments:text(row,'comments')};
    if(candidates.has(key)){
      const old=candidates.get(key);old.issue=benchmarkAppendUniqueText_(old.issue,issue);old.comments=benchmarkAppendUniqueText_(old.comments,candidate.comments);
    }else candidates.set(key,candidate);
  });
  return Array.from(candidates.values());
}

function importBenchmarkSetBCandidates() {
  return withBenchmarkLock_(()=>{
    const props=PropertiesService.getScriptProperties(),raw=props.getProperty('BENCHMARK_SET_B_SOURCES');
    let sources;try{sources=JSON.parse(raw||'[]');}catch(_){throw new Error('BENCHMARK_SET_B_SOURCES must be a JSON list of spreadsheetId and sheetName.');}
    if(!Array.isArray(sources)||!sources.length)throw new Error('Configure the reviewed source spreadsheet/tab list before importing candidates.');
    const ss=SpreadsheetApp.openById(getBenchmarkSpreadsheetId_());
    const candidates=[];
    sources.forEach(source=>{
      if(!source.spreadsheetId||!source.sheetName)throw new Error('Each candidate source needs a spreadsheetId and exact sheetName.');
      const book=SpreadsheetApp.openById(source.spreadsheetId),sheet=book.getSheetByName(source.sheetName);
      if(!sheet)throw new Error('Candidate source tab not found: '+source.sheetName);
      let references={};
      if(source.referenceSheet){const ref=book.getSheetByName(source.referenceSheet);if(!ref)throw new Error('Reference tab not found.');references=benchmarkProblemCodesByFile_(ref.getDataRange().getValues());}
      candidates.push(...buildBenchmarkSetBCandidates_(source,sheet.getDataRange().getValues(),references));
    });
    let sheet=ss.getSheetByName('BenchmarkSetBCandidates');
    if(!sheet){sheet=ss.insertSheet('BenchmarkSetBCandidates');sheet.appendRow(['Source Spreadsheet ID','Source Tab','Source Row','FCP Code','Flowchart URL','Flowchart File ID','Issue Reason','RCA','Debugging Status','Debugging Comments','Expected Verdict','Reviewer','Decision','Reviewed At','Baseline Submission ID','Baseline Verdict']);sheet.setFrozenRows(1);}
    const existing=new Set(sheet.getDataRange().getValues().slice(1).map(r=>String(r[5])+'|'+String(r[3])));
    let count=0;
    candidates.forEach(c=>{const key=c.file+'|'+c.code;if(existing.has(key))return;appendBenchmarkRows_(sheet,[[c.sourceSpreadsheet,c.sourceTab,c.sourceRow,c.code,c.url,c.file,c.issue,c.rca,c.debuggingStatus,c.comments,'','','PENDING','','','']]);existing.add(key);count++;});
    return count+' candidate rows imported. Fixed Set B was not changed.';
  });
}

function addApprovedBenchmarkSetBCandidates() {
  return withBenchmarkLock_(()=>{
    const ss=SpreadsheetApp.openById(getBenchmarkSpreadsheetId_()),source=ss.getSheetByName('BenchmarkSetBCandidates'),target=ss.getSheetByName('BenchmarkSetB');
    if(!source||!target)throw new Error('Candidate and fixed Set B tabs are required.');
    const known=new Set(target.getDataRange().getValues().slice(1).map(r=>benchmarkFileId_(r[4])));
    const rows=source.getDataRange().getValues().slice(1).filter(r=>String(r[12]).toUpperCase()==='APPROVED');
    const approved=[];
    rows.forEach(r=>{
      if(known.has(String(r[5])))return;
      const expected=normalizeBenchmarkVerdict_(r[10]),baseline=normalizeBenchmarkVerdict_(r[15]);
      if(!['AC','WA','RTE','TLE','CE','MLE','OLE','PE'].includes(expected)||!r[11]||!r[13]||!r[6]||!r[14]||!baseline)throw new Error('An approved candidate is missing reviewer, date, expected verdict, issue or baseline evidence.');
      if(benchmarkFileId_(r[4])!==String(r[5]))throw new Error('Candidate File ID does not match its URL.');
      approved.push(r);known.add(String(r[5]));
    });
    if(target.getLastRow()-1+approved.length>50)throw new Error('Set B exceeds its approved 15–50 target; review the selection before adding items.');
    approved.forEach(r=>target.appendRow([r[1],r[2],r[13],r[3],r[4],r[14],r[15],'',r[6]]));
    prepareBenchmarkDatasetReviewUnlocked_(ss,approved);
    return approved.length+' approved cases appended. Existing Set B rows and historical runs were preserved.';
  });
}

function prepareBenchmarkDatasetReviewUnlocked_(ss,candidates) {
  let review=ss.getSheetByName('BenchmarkDatasetReview');
  if(!review){review=ss.insertSheet('BenchmarkDatasetReview');review.appendRow(['Set ID','Flowchart File ID','FCP Code','Expected Verdict','Reviewer','Decision','Reason','Reviewed At','Flowchart URL','Baseline Verdict','Source Tab','Source Row']);review.setFrozenRows(1);}
  const known=new Set(review.getDataRange().getValues().slice(1).map(r=>[r[0],r[1],r[2]].join('|')));
  candidates.forEach(r=>{const key=['BenchmarkSetB',r[5],r[3]].join('|');if(!known.has(key))review.appendRow(['BenchmarkSetB',r[5],r[3],r[10],r[11],'APPROVED',r[6],r[13],r[4],r[15],r[1],r[2]]);});
}

/** Explicit policy confirmation records the decision; it never changes dataset rows. */
function recordBenchmarkSetAPolicy(policy,approver) {
  if(!['25x8','40x5'].includes(String(policy)))throw new Error('Choose the explicit 25x8 or 40x5 policy.');
  if(!String(approver||'').trim())throw new Error('A named policy approver is required.');
  const props=PropertiesService.getScriptProperties();
  props.setProperty('BENCHMARK_SET_A_POLICY',String(policy));
  props.setProperty('BENCHMARK_SET_A_POLICY_APPROVER',String(approver).trim());
  props.setProperty('BENCHMARK_SET_A_POLICY_APPROVED_AT',new Date().toISOString());
  return 'Set A policy recorded. No dataset row was changed; validate the selection and human reviews before freezing.';
}

function validateBenchmarkSetAPolicy_(dataset,policy) {
  if(!['25x8','40x5'].includes(String(policy)))throw new Error('Set A policy has not been approved. Confirm 25x8 or 40x5 first.');
  const [problems,perProblem]=policy.split('x').map(Number),counts=new Map();
  dataset.items.forEach(item=>counts.set(item.code,(counts.get(item.code)||0)+1));
  if(counts.size!==problems||Array.from(counts.values()).some(count=>count!==perProblem))throw new Error('Set A selection does not match approved '+policy+' policy.');
  if(policy==='25x8'&&dataset.items.some(item=>Number(item.originalSourceRow)<201))throw new Error('The 25x8 policy requires source rows from 201 onward.');
  return true;
}
