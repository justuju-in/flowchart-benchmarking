/** Per-entry model choice. Form questions and shared provider defaults stay unchanged. */
var EVALUATION_MODEL_CHOICE_COLUMN_ = 'Choose Model';
var EVALUATION_MODEL_WAITING_ = 'AWAITING_MODEL';
var EVALUATION_RERUN_PREFIX_ = 'Run again — ';
var EVALUATION_MODEL_SOURCE_PROPERTY_ = 'EVALUATION_MODEL_SOURCE_SPREADSHEET_ID';

function getAvailableEvaluationModels_() {
  var cfg=getConfig(),props=PropertiesService.getScriptProperties().getProperties();
  var configured={gemini:[cfg.geminiModel],openai:[cfg.openaiModel]};
  if(props.BENCHMARK_MODEL_OPTIONS){
    var parsed;try{parsed=JSON.parse(props.BENCHMARK_MODEL_OPTIONS);}catch(_){throw new Error('Configured model options must be valid JSON.');}
    ['gemini','openai'].forEach(function(provider){
      if(parsed[provider]!==undefined){
        if(!Array.isArray(parsed[provider]))throw new Error('Configured models must be lists.');
        configured[provider]=parsed[provider];
      }
    });
  }
  var options=[],seen={};
  ['gemini','openai'].forEach(function(provider){
    var keyName=provider==='gemini'?cfg.geminiApiKeyProperty:cfg.openaiApiKeyProperty;
    if(!String(props[keyName]||'').trim())return;
    configured[provider].forEach(function(value){
      var model=String(value||'').trim();
      if(!/^[A-Za-z0-9][A-Za-z0-9._:-]{0,127}$/.test(model)||/^(?:sk-|AIza)/.test(model))throw new Error('A configured model ID is invalid. API keys must never be model names.');
      var key=provider+'|'+model;if(seen[key])return;seen[key]=true;
      options.push({provider:provider,model:model,label:(provider==='gemini'?'Gemini':'OpenAI')+' | '+model});
    });
  });
  return options;
}

function resolveEvaluationModelChoice_(choice) {
  var option=getAvailableEvaluationModels_().filter(function(item){return item.label===String(choice||'').trim();})[0];
  if(!option)throw new Error('Selected model is unavailable: its provider key is missing or the model is no longer configured. Choose an available option.');
  return option;
}

/** Return the label that belongs to an already-completed result row.
 * Older rows may not have the newer request fields, so fall back to the
 * saved model name when it matches one current dropdown option. */
function recordedEvaluationModelChoice_(read) {
  var saved=String(read('Last Model Choice')||'').trim();
  var provider=String(read('Requested Provider')||'').trim().toLowerCase();
  var model=String(read('Model Used')||read('Requested Model')||'').trim();
  if(!model)return saved;
  var options=getAvailableEvaluationModels_();
  var match=options.filter(function(item){return item.provider===provider&&item.model===model;})[0];
  if(!match&&!provider)match=options.filter(function(item){return item.model===model;})[0];
  return match?match.label:saved;
}

function ensureEvaluationModelSelectionColumns_(sheet) {
  var columns={};
  ['Choose Model','Error Message','Evaluation Request ID','Evaluation Started At','Evaluation Finished At','Last Model Choice','Requested Provider','Requested Model','Requested Reasoning','Baseline Model','Baseline Submission ID','Baseline Verdict','Baseline Code URL'].forEach(function(name){columns[name]=ensureEvaluationMetadataColumn_(sheet,name);});
  if(columns['Choose Model']!==5){
    var headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
    if(!['Timestamp','Email Address','Problem Number','Upload your Flowchart'].every(function(name,i){return headers[i]===name;}))throw new Error('Cannot position the model dropdown: evaluation input headers do not match.');
    sheet.moveColumns(sheet.getRange(1,columns['Choose Model'],1,1),5);
    headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
    Object.keys(columns).forEach(function(name){columns[name]=headers.indexOf(name)+1;});
  }
  return columns;
}

function setEvaluationModelDropdown_(sheet,firstRow,rowCount) {
  var columns=ensureEvaluationModelSelectionColumns_(sheet),options=getAvailableEvaluationModels_();
  var range=sheet.getRange(firstRow,columns[EVALUATION_MODEL_CHOICE_COLUMN_],Math.max(1,rowCount),1);
  if(options.length){
    var labels=options.map(function(item){return item.label;});
    var commands=labels.map(function(label){return EVALUATION_RERUN_PREFIX_+label;});
    var rule=SpreadsheetApp.newDataValidation().requireValueInList(labels.concat(commands),true).setAllowInvalid(false).build();
    range.setDataValidation(rule);
  }else if(range.clearDataValidations)range.clearDataValidations();
  sheet.getRange(1,columns[EVALUATION_MODEL_CHOICE_COLUMN_]).setNote('Select one model. Only providers with a saved API key are listed. Selection automatically generates code and submits it for judging. Choosing another model on a finished row creates a separate result; old results stay unchanged.');
  return options;
}

/** Append a complete awaiting-choice row, rather than starting the default provider. */
function appendEvaluationFormRow_(source,sheet,item) {
  var columns=ensureEvaluationModelSelectionColumns_(sheet),headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0],row=Array(headers.length).fill('');
  [item.timestamp,item.email,item.problemCode,item.flowchartUrl].forEach(function(value,i){row[i]=value;});
  row[headers.indexOf('Status')]=EVALUATION_MODEL_WAITING_;
  var options=getAvailableEvaluationModels_();
  if(!options.length){row[headers.indexOf('Status')]='ERROR';row[columns['Error Message']-1]='No configured Gemini or OpenAI API key is available. Contact the project administrator.';}
  sheet.appendRow(row);
  setEvaluationModelDropdown_(sheet,sheet.getLastRow(),1);
  return sheet.getLastRow();
}

/** Installed automatically by the already-authorized Form/pipeline setup. */
function ensureEvaluationModelSelectionTrigger_(source) {
  var props=PropertiesService.getScriptProperties(),saved=props.getProperty(EVALUATION_MODEL_SOURCE_PROPERTY_);
  if(saved&&saved!==source.getId())throw new Error('Model-selection source workbook differs from its saved identity.');
  if(!saved)props.setProperty(EVALUATION_MODEL_SOURCE_PROPERTY_,source.getId());
  var ids={};ids[source.getId()]=true;
  getEvaluationRoutes_(source).forEach(function(route){
    try{ids[parseEvaluationDestinationUrl_(route.url).spreadsheetId]=true;}
    catch(error){route.configSheet.getRange(route.row,4).setValue(sanitizeEvaluationError_(error.message));}
  });
  var installed={};ScriptApp.getProjectTriggers().forEach(function(trigger){
    if(trigger.getHandlerFunction()==='onEvaluationModelSelected'&&trigger.getEventType()===ScriptApp.EventType.ON_EDIT)installed[trigger.getTriggerSourceId()]=true;
  });
  Object.keys(ids).forEach(function(id){if(!installed[id])ScriptApp.newTrigger('onEvaluationModelSelected').forSpreadsheet(id).onEdit().create();});
}

/** Queue one complete request atomically under the caller's Script lock. */
function queueEvaluationModelChoice_(source,sheet,rowNumber,choice) {
  var columns=ensureEvaluationModelSelectionColumns_(sheet),data=sheet.getDataRange().getValues(),headers=data[0],row=data[rowNumber-1];
  if(!row||rowNumber<2)throw new Error('Choose a flowchart row, not the header.');
  var read=function(name){var i=headers.indexOf(name);return i<0?'':row[i];};
  if(!row[1]||!row[2]||!row[3])throw new Error('This row needs its original email, problem and flowchart link.');
  var previous=EVALUATION_CONTEXT_;EVALUATION_CONTEXT_={source:source,sheet:sheet};
  try{if(!isCopiedFormSubmission_(sheet,data,rowNumber-1,getCopiedFormSubmissionKeys_(source)))throw new Error('This input does not belong to a registered Form response/destination.');}
  finally{EVALUATION_CONTEXT_=previous;}
  var rerun=String(choice).indexOf(EVALUATION_RERUN_PREFIX_)===0;
  if(rerun && read('Choose Model')!==choice)return null;
  var option=resolveEvaluationModelChoice_(rerun?choice.slice(EVALUATION_RERUN_PREFIX_.length):choice),last=String(read('Last Model Choice')||''),state=String(read('Status')||'');
  // A previous version stored the comparison choice on the original result.
  // Restore the pinned model before any duplicate or busy-state return.
  var recordedChoice=recordedEvaluationModelChoice_(read);
  // Under the script lock, the edited cell distinguishes a fresh selection
  // from a delayed delivery of an edit already handled and restored.
  if(last && read('Choose Model') && read('Choose Model')!==choice)return null;
  if(recordedChoice && read('Choose Model')!==recordedChoice){
    sheet.getRange(rowNumber,columns['Choose Model']).setValue(recordedChoice);
  }
  if(last && last!==recordedChoice){
    sheet.getRange(rowNumber,columns['Last Model Choice']).setValue(recordedChoice);
  }
  if(!rerun && last && recordedChoice===option.label)return null;
  if(/^(NEW|GENERATING|SUBMITTING|GEMINI_DONE|JUDGE_SUBMITTED)$/.test(state))throw new Error('This entry is already processing. Wait for its result before selecting another model.');
  var target=rowNumber,record;
  if(state===EVALUATION_MODEL_WAITING_||(!state&&!read('Code File URL')&&!read('Submission ID'))){record=row.slice();}
  else{
    record=Array(sheet.getLastColumn()).fill('');for(var i=0;i<4;i++)record[i]=row[i];
    [['Baseline Model',read('Model Used')],['Baseline Submission ID',read('Submission ID')],['Baseline Verdict',read('Verdict')],['Baseline Code URL',read('Code File URL')]].forEach(function(pair){record[columns[pair[0]]-1]=pair[1]||'';});
    target=sheet.getLastRow()+1;
    if(rerun && !recordedChoice)sheet.getRange(rowNumber,columns['Choose Model']).setValue('');
    if(!last)sheet.getRange(rowNumber,columns['Last Model Choice']).setValue(recordedChoice);
  }
  while(record.length<sheet.getLastColumn())record.push('');
  record[headers.indexOf('Status')]='NEW';
  record[columns['Choose Model']-1]=option.label;record[columns['Last Model Choice']-1]=option.label;
  record[columns['Requested Provider']-1]=option.provider;record[columns['Requested Model']-1]=option.model;record[columns['Requested Reasoning']-1]='default';
  record[columns['Evaluation Request ID']-1]=Utilities.getUuid();record[columns['Error Message']-1]='';record[columns['Evaluation Started At']-1]='';record[columns['Evaluation Finished At']-1]='';
  if(target===rowNumber)sheet.getRange(target,1,1,record.length).setValues([record]);else sheet.appendRow(record);
  if(target===rowNumber)sheet.getRange(rowNumber,columns['Last Model Choice']).setValue(option.label);
  sheet.getRange(rowNumber,columns['Choose Model']).setNote('Evaluation request is recorded in row '+target+'. Original saved code and verdict were retained.');
  setEvaluationModelDropdown_(sheet,target,1);SpreadsheetApp.flush();
  return {sheet:sheet,row:target,provider:option.provider,model:option.model};
}

function runSelectedEvaluationRow_(source,sheet,rowNumber) {
  var previous=EVALUATION_CONTEXT_;EVALUATION_CONTEXT_={source:source,sheet:sheet};
  var columns=ensureEvaluationModelSelectionColumns_(sheet);
  try{
    var data=sheet.getDataRange().getValues(),headers=data[0],row=data[rowNumber-1];
    if(String(row[headers.indexOf('Status')])!=='NEW')return;
    sheet.getRange(rowNumber,headers.indexOf('Status')+1).setValue('GENERATING');
    sheet.getRange(rowNumber,columns['Evaluation Started At']).setValue(new Date());SpreadsheetApp.flush();
    if(!processFlowchartWithGemini(sheet,data,rowNumber-1))throw new Error('Code generation or Drive save failed. No new judge submission was sent.');
    data=sheet.getDataRange().getValues();headers=data[0];
    if(!data[rowNumber-1][headers.indexOf('Submission ID')]){
      sheet.getRange(rowNumber,headers.indexOf('Status')+1).setValue('SUBMITTING');SpreadsheetApp.flush();
      if(!submitCodeToDomJudge(sheet,data,rowNumber-1))throw new Error('Judge submission could not be confirmed. Inspect the judge before retrying; no automatic resubmission will occur.');
    }
    data=sheet.getDataRange().getValues();pollVerdictForSubmission(sheet,data,rowNumber-1);
    var finished=sheet.getDataRange().getValues();
    if(String(finished[rowNumber-1][finished[0].indexOf('Status')])==='VERDICT_READY')sheet.getRange(rowNumber,columns['Evaluation Finished At']).setValue(new Date());
  }catch(error){recordEvaluationItemError_(sheet,rowNumber,String(error.message||error));}
  finally{EVALUATION_CONTEXT_=previous;}
}

function onEvaluationModelSelected(e) {
  if(!e||!e.range)return;
  var range=e.range,sheet=range.getSheet();
  if(range.getRow()<2||range.getNumRows()!==1||range.getNumColumns()!==1)return;
  var headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0];
  if(headers[range.getColumn()-1]!==EVALUATION_MODEL_CHOICE_COLUMN_)return;
  var lock=LockService.getScriptLock();
  if(!lock.tryLock(1000)){range.setNote('Another request is processing. Your model choice is saved; the automatic worker will collect it.');return;}
  try{
    if(!e.value){
      var state=String(sheet.getRange(range.getRow(),headers.indexOf('Status')+1).getValues()[0][0]||'');
      if(state==='ERROR')sheet.getRange(range.getRow(),ensureEvaluationMetadataColumn_(sheet,'Last Model Choice')).setValue('');
      return;
    }
    var id=PropertiesService.getScriptProperties().getProperty(EVALUATION_MODEL_SOURCE_PROPERTY_);
    if(!id)throw new Error('Automatic model selection is not initialized. The next authorized Form/pipeline execution will initialize it.');
    var source=SpreadsheetApp.openById(id),job=queueEvaluationModelChoice_(source,sheet,range.getRow(),e.value);
    if(job)runSelectedEvaluationRow_(source,job.sheet,job.row);
  }catch(error){recordEvaluationModelChoiceError_(sheet,range.getRow(),error);}
  finally{SpreadsheetApp.flush();lock.releaseLock();}
}

function recordEvaluationModelChoiceError_(sheet,row,error) {
  var columns=ensureEvaluationModelSelectionColumns_(sheet),message=sanitizeEvaluationError_(String(error.message||error));
  sheet.getRange(row,columns['Error Message']).setValue(message);
  sheet.getRange(row,columns['Choose Model']).setNote(message);
  var values=sheet.getDataRange().getValues(),state=String(values[row-1][values[0].indexOf('Status')]||'');
  if(!state||state===EVALUATION_MODEL_WAITING_)sheet.getRange(row,values[0].indexOf('Status')+1).setValue('ERROR');
}

/** Also recovers saved edits when an on-edit event met a busy lock. */
function collectEvaluationModelChoices_(source,sheet) {
  setEvaluationModelDropdown_(sheet,2,Math.max(1,sheet.getLastRow()-1));
  var data=sheet.getDataRange().getValues(),headers=data[0],choice=headers.indexOf('Choose Model'),last=headers.indexOf('Last Model Choice'),started=headers.indexOf('Evaluation Started At'),request=headers.indexOf('Evaluation Request ID');
  data.slice(1).forEach(function(row,index){
    var state=String(row[headers.indexOf('Status')]||'');
    if(row[request]&&/^(GENERATING|SUBMITTING)$/.test(state)&&row[started]&&Date.now()-new Date(row[started]).getTime()>10*60*1000){
      recordEvaluationItemError_(sheet,index+2,'Processing was interrupted or timed out. Inspect saved code/submission before retrying; this request will not be repeated automatically.');return;
    }
    if(!row[choice]||String(row[choice])===String(row[last]||''))return;
    try{queueEvaluationModelChoice_(source,sheet,index+2,row[choice]);}catch(error){recordEvaluationModelChoiceError_(sheet,index+2,error);}
  });
}

function openSelectedFlowchartModelChoice() {
  var source=SpreadsheetApp.getActiveSpreadsheet(),sheet=source.getActiveSheet(),range=sheet.getActiveRange();
  if(!range||range.getRow()<2)throw new Error('Select the row containing your flowchart first.');
  var row=sheet.getRange(range.getRow(),1,1,sheet.getLastColumn()).getValues()[0],previous=EVALUATION_CONTEXT_;
  EVALUATION_CONTEXT_={source:source,sheet:sheet};
  try{if(!isEvaluationDestinationRow_(sheet,row))throw new Error('Open the common or registered evaluation results tab, not the raw Form response tab.');}
  finally{EVALUATION_CONTEXT_=previous;}
  setEvaluationModelDropdown_(sheet,range.getRow(),1);
  sheet.setActiveRange(sheet.getRange(range.getRow(),ensureEvaluationMetadataColumn_(sheet,'Choose Model')));
}
