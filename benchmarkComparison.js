/** Pure comparison validation/classification used by reports and tests. */
function buildBenchmarkComparison_(runA, runB, resultValues) {
  const completed = status => ['COMPLETE','COMPLETED','COMPLETED_WITH_ERRORS'].includes(String(status).toUpperCase());
  if (!completed(runA.status) || !completed(runB.status)) throw new Error('Both runs must be completed before comparison.');
  for (const key of ['setId','datasetHash','promptVersion','promptHash','contestId','mappingVersion','judgeBaseUrl','mappingFormat']) {
    if (!String(runA[key] ?? '').trim() || !String(runB[key] ?? '').trim()) throw new Error('Legacy/incomplete run receipt: missing ' + key + '.');
    if (String(runA[key]) !== String(runB[key])) throw new Error('Runs differ in ' + key + '; comparison was stopped.');
  }
  const headers = resultValues[0] || [];
  const fileColumn=headers.indexOf('Flowchart File ID');
  if(fileColumn<0)throw new Error('Results need immutable Flowchart File ID receipts.');
  const receiptColumn = headers.indexOf('Judge Submission Receipt');
  function originalRoute(run, row) {
    const contests = String(run.contestId).split(',').map(value => value.trim()).filter(Boolean);
    const raw = row[receiptColumn];
    if (!raw) {
      // Older receipts identify an exact contest only for a single-contest run.
      if (contests.length !== 1) throw new Error('Missing original contest for a multi-contest result.');
      return {contest:contests[0]};
    }
    let route;
    try { route = JSON.parse(raw); } catch (_) { throw new Error('Invalid judge submission receipt.'); }
    if (!route || route.run !== run.id || route.judge !== run.judgeBaseUrl ||
        !contests.includes(route.contest) || !route.problem || route.file !== row[fileColumn] ||
        route.code !== benchmarkRunProblemCode_(row[3]) || route.submission !== String(row[11])) {
      throw new Error('Judge submission receipt differs from the saved run or item.');
    }
    return route;
  }
  const maps = new Map([[runA.id,new Map()],[runB.id,new Map()]]);
  for(const row of resultValues.slice(1)){
    const target=maps.get(String(row[0]));if(!target)continue;
    const owner=String(row[0])===runA.id?runA:runB;
    if(String(row[7])!==String(owner.model)||String(row[8])!==String(owner.reasoning))throw new Error('Result model/reasoning differs from its run receipt.');
    const code=benchmarkRunProblemCode_(row[3]);
    const file=String(row[fileColumn]||'');
    if(!file||!code||benchmarkFileId_(row[4])!==file)throw new Error('Result identity does not match its saved flowchart URL.');
    const key=file+'|'+code;
    if(owner.expectedItems&&!owner.expectedItems[key])throw new Error('Result item does not belong to its run snapshot.');
    if(target.has(key))throw new Error('Duplicate immutable flowchart identity in '+row[0]+'.');
    target.set(key,row);
  }
  const totals={SAME_VERDICT:0,'AC→WA':0,'WA→AC':0,OTHER_CHANGED:0,NOT_RUN:0,NOT_COMPARABLE:0};
  const keys=Array.from(new Set([...maps.get(runA.id).keys(),...maps.get(runB.id).keys(),...Object.keys(runA.expectedItems||{}),...Object.keys(runB.expectedItems||{})])).sort();
  if(!keys.length)throw new Error('Both runs have no result items.');
  const output=[];
  const finalVerdicts=new Set(['AC','WA','RTE','TLE','CE','MLE','OLE','PE']);
  keys.forEach(key=>{
    const a=maps.get(runA.id).get(key),b=maps.get(runB.id).get(key);
    const va=a?normalizeBenchmarkVerdict_(a[12]):'',vb=b?normalizeBenchmarkVerdict_(b[12]):'';
    let category,reason='';
    if(!a||!b){category='NOT_RUN';reason='Item missing from '+(!a?runA.id:runB.id);}
    else if(a[9]!=='VERDICT_READY'||b[9]!=='VERDICT_READY'||!finalVerdicts.has(va)||!finalVerdicts.has(vb)){
      category='NOT_COMPARABLE';reason='Run A: '+a[9]+' '+String(a[17]||'')+'; Run B: '+b[9]+' '+String(b[17]||'');
    } else {
      const left = originalRoute(runA, a), right = originalRoute(runB, b);
      if (left.contest !== right.contest || (left.problem && right.problem && left.problem !== right.problem)) {
        throw new Error('Results differ in original contest or problem for ' + key + '.');
      }
      if(va===vb)category='SAME_VERDICT';
      else if(va==='AC'&&vb==='WA')category='AC→WA';
      else if(va==='WA'&&vb==='AC')category='WA→AC';
      else category='OTHER_CHANGED';
    }
    totals[category]++;
    const expected=(runA.expectedItems||{})[key]||(runB.expectedItems||{})[key];
    const item=a||b||{3:expected.code,4:expected.url};
    output.push([key,item[4],benchmarkRunProblemCode_(item[3]),a?a[6]:'',b?b[6]:'',
      runA.id,runA.provider,runA.model,runA.reasoning,a?a[9]:'NOT_RUN',va,
      runB.id,runB.provider,runB.model,runB.reasoning,b?b[9]:'NOT_RUN',vb,
      category,reason,runA.setId,runA.datasetHash,runA.promptVersion,runA.promptHash,runA.contestId,runA.mappingVersion]);
  });
  return {headers:['Item ID','Flowchart URL','FCP Code','Baseline A','Baseline B','Run A','Provider A','Model A','Reasoning A','Status A','Verdict A','Run B','Provider B','Model B','Reasoning B','Status B','Verdict B','Comparison','Reason','Set ID','Dataset Hash','Prompt Version','Prompt SHA256','Contest ID','Mapping Version'],rows:output,totals:totals};
}

function benchmarkComparisonRun_(record) {
  return {id:String(record.row[0]),status:record.row[4],model:record.row[2],reasoning:record.row[3],
    judgeBaseUrl:record.get('Judge Base URL'),mappingFormat:record.get('Mapping Format'),
    provider:record.get('Provider'),setId:record.get('Set ID'),datasetHash:record.get('Dataset Hash'),
    promptVersion:record.get('Prompt Version'),promptHash:record.get('Prompt SHA256'),contestId:record.get('Contest ID'),mappingVersion:record.get('Mapping Version')};
}

function createBenchmarkComparisonReport_(runA,runB,existingAction) {
  const a=String(runA||'').trim(),b=String(runB||'').trim();
  if(!a||!b||a===b)throw new Error('Choose two different Run IDs.');
  return withBenchmarkLock_(()=>{
    const ss=SpreadsheetApp.openById(getBenchmarkSpreadsheetId_());
    const first=getBenchmarkRunRecord_(ss,a),second=getBenchmarkRunRecord_(ss,b);
    const results=ss.getSheetByName('BenchmarkResults');
    const aRun=benchmarkComparisonRun_(first),bRun=benchmarkComparisonRun_(second);
    const receipts=benchmarkReceiptSheet_(ss).getDataRange().getValues().slice(1);
    for(const [run,record] of [[aRun,first],[bRun,second]]){
      const items=receipts.filter(r=>String(r[0])===run.id);
      if(items.length!==Number(record.row[7])||items.some(r=>String(r[2])!==String(run.datasetHash)))throw new Error('Run item receipt is incomplete or changed.');
      run.expectedItems={};
      items.forEach(r=>{if(run.expectedItems[r[3]])throw new Error('Duplicate run receipt identity.');run.expectedItems[r[3]]={code:r[5],url:r[7]};});
    }
    const comparison=buildBenchmarkComparison_(aRun,bRun,results.getDataRange().getValues());
    const base=('BenchmarkComparison_'+a+'_'+b).replace(/[^A-Za-z0-9_-]/g,'_');
    let name=base;
    if(ss.getSheetByName(base)){
      if(!['refresh','new'].includes(String(existingAction||'').toLowerCase()))throw new Error('Report already exists. Choose Refresh or Create New. Previous snapshots are always retained.');
      let version=2;while(ss.getSheetByName(base+'_'+version))version++;
      name=base+'_'+version;
    }
    const report=ss.insertSheet(name);
    const created=new Date();
    const rows=[comparison.headers.concat('Created At'),...comparison.rows.map(row=>row.concat(created))];
    report.getRange(1,1,rows.length,rows[0].length).setValues(rows);report.setFrozenRows(1);
    const summary=[['Classification','Count'],...Object.entries(comparison.totals)];
    report.getRange(rows.length+3,1,summary.length,2).setValues(summary);
    if(ss.setActiveSheet)ss.setActiveSheet(report);
    return name+' created. All six comparison totals are included; previous snapshots are unchanged.';
  });
}
