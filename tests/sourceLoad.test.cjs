const test=require('node:test'),assert=require('node:assert/strict'),fs=require('node:fs'),vm=require('node:vm'),cp=require('node:child_process');
test('all Apps Script files load together without provider requests or global declaration conflicts',()=>{
 const tracked=cp.execFileSync('git',['ls-files','*.js'],{encoding:'utf8'}).trim().split('\n');
 const newFiles=cp.execFileSync('git',['ls-files','--others','--exclude-standard','*.js'],{encoding:'utf8'}).trim().split('\n').filter(Boolean);
 let network=0;
 const ctx=vm.createContext({console:{log(){},warn(){},error(){}},PropertiesService:{getScriptProperties:()=>({getProperties:()=>({}),getProperty:()=>null})},UrlFetchApp:{fetch(){network++;throw new Error('No network requests allowed during script load.');}}});
 for(const file of [...new Set([...tracked,...newFiles])].sort())vm.runInContext(fs.readFileSync(file,'utf8'),ctx,{filename:file});
 assert.equal(network,0);assert.equal(typeof ctx.processOpenAIImageRequest,'function');assert.equal(typeof ctx.buildBenchmarkComparison_,'function');assert.equal(typeof ctx.downloadBenchmarkReportCsv,'function');
});
