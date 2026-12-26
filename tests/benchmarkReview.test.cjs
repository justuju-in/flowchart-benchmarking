const test=require('node:test'),assert=require('node:assert/strict');const {benchmarkEnvironment}=require('./fixtures/benchmark.cjs');
test('Set B intake requires a documented issue and resolves numeric refs only by verified file mapping',()=>{const {ctx}=benchmarkEnvironment(),file='a'.repeat(25),url='https://drive.google.com/open?id='+file,headers=['flowchart','f_id','issue_reported','rca','debugging_status','debugging_comments'];const rows=[headers,[url,123,'Condition changed','root','review','notes']];assert.throws(()=>ctx.buildBenchmarkSetBCandidates_({spreadsheetId:'source',sheetName:'Analysis'},rows,{}),/verified FCP mapping/);const out=ctx.buildBenchmarkSetBCandidates_({spreadsheetId:'source',sheetName:'Analysis'},rows,{[file]:'FCP033'});assert.equal(out[0].code,'FCP033');assert.equal(out[0].issue,'issue_reported: Condition changed');assert.equal(out[0].sourceRow,2);});
test('review worksheet never invents expected verdicts or approvals',()=>{const {ctx,tabs}=benchmarkEnvironment();delete tabs.BenchmarkDatasetReview;ctx.prepareBenchmarkDatasetReview();const row=tabs.BenchmarkDatasetReview.rows[1];assert.equal(row[3],'');assert.equal(row[4],'');assert.equal(row[5],'PENDING');});

test('human expected verdict and approval are snapshotted and changes create a different dataset version',()=>{const {ctx,tabs}=benchmarkEnvironment();ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');const first=tabs.BenchmarkRuns.rows[1][tabs.BenchmarkRuns.rows[0].indexOf('Dataset Hash')];ctx.queueBenchmarkRun();const h=tabs.BenchmarkResults.rows[0];assert.equal(tabs.BenchmarkResults.rows[1][h.indexOf('Expected Verdict')],'AC');assert.equal(tabs.BenchmarkResults.rows[1][h.indexOf('Review Approved By')],'Fixture reviewer');tabs.BenchmarkDatasetReview.rows[1][3]='WA';ctx.createConfiguredBenchmarkRun('BenchmarkSetA','gemini-test','medium','all');const second=tabs.BenchmarkRuns.rows[2][tabs.BenchmarkRuns.rows[0].indexOf('Dataset Hash')];assert.notEqual(first,second);});

test('unflagged historical rows are skipped rather than treated as reviewed candidates',()=>{const {ctx}=benchmarkEnvironment();const data=[['flowchart','f_id','issue_reported'],['https://drive.google.com/open?id='+'a'.repeat(25),'FCP001','']];assert.equal(ctx.buildBenchmarkSetBCandidates_({sheetName:'Source',spreadsheetId:'book'},data,{}).length,0);});


test('Analysis and FROM-JUN-1 headers import documented text but not boolean flags',()=>{
 const {ctx}=benchmarkEnvironment(),file='a'.repeat(25),url='https://drive.google.com/open?id='+file;
 const source={spreadsheetId:'source',sheetName:'Analysis'};
 const rows=[['problem_id','url','Verdict change','June 16 comments','Guideline violation comments'],['FCP033',url,true,'',''],['FCP033',url,true,'condition reversed','bad connector']];
 const out=ctx.buildBenchmarkSetBCandidates_(source,rows,{});assert.equal(out.length,1);assert.equal(out[0].sourceRow,3);assert.match(out[0].issue,/condition reversed/);assert.match(out[0].issue,/bad connector/);
 const historical=[['problem_id','image_url','prod_run_fc_to_code','guidelines-violations','comments'],['FCP033',url,'Y','N',''],['FCP033',url,'extra branch inserted','Y','wrong logic']];
 assert.equal(ctx.buildBenchmarkSetBCandidates_(source,historical,{}).length,1);
 assert.throws(()=>ctx.buildBenchmarkSetBCandidates_(source,rows,{[file]:'FCP034'}),/conflicts/);
});
