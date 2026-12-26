/** Optional email-to-results routing. User destinations live in the workbook,
 * never in reusable source code. The existing shared ledger is the default. */
var EVALUATION_CONTEXT_ = null;
var EVALUATION_ROUTES_TAB_ = 'EvaluationDestinations';

function getEvaluationRoutes_(source) {
  var sheet = source.getSheetByName(EVALUATION_ROUTES_TAB_);
  if (!sheet || sheet.getLastRow() < 2) return [];
  var rows = sheet.getDataRange().getDisplayValues();
  var expected = ['Email Address', 'Destination URL', 'Enabled', 'Last Error'];
  if (!expected.every(function(name, i) { return rows[0][i] === name; })) {
    throw new Error('EvaluationDestinations headers must be: ' + expected.join(', '));
  }
  var seen = {};
  return rows.slice(1).map(function(row, i) {
    var email = String(row[0] || '').trim().toLowerCase();
    if (!email && !row[1]) return null;
    if (String(row[2]).trim().toLowerCase() === 'false') return null;
    if (!email) throw new Error('EvaluationDestinations row ' + (i + 2) + ': email is required.');
    if (seen[email]) throw new Error('Duplicate destination registration for ' + email + '.');
    seen[email] = true;
    return {email: email, url: String(row[1] || '').trim(), configSheet: sheet, row: i + 2};
  }).filter(function(route) { return route !== null; });
}

function parseEvaluationDestinationUrl_(url) {
  var match = String(url).match(/^https:\/\/docs\.google\.com\/spreadsheets\/d\/([\w-]+)\//);
  var gid = String(url).match(/[?#&]gid=(\d+)(?:&|$)/);
  if (!match || !gid) throw new Error('Destination must be a Google Sheets tab link containing gid.');
  return {spreadsheetId: match[1], sheetId: Number(gid[1])};
}

function evaluationSheetIdentity_(sheet) {
  return sheet.getParent().getId() + ':' + sheet.getSheetId();
}

function ensureEvaluationHeaders_(source, sheet) {
  if (sheet.getLastRow() === 0) {
    var common = source.getSheetByName(getConfig().masterSheet);
    var headers = common && common.getLastColumn() ?
      common.getRange(1, 1, 1, common.getLastColumn()).getValues()[0] : getConfig().masterSheetColumns;
    sheet.appendRow(headers);
  }
  var actual = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  var first = ['Timestamp', 'Email Address', 'Problem Number', 'Upload your Flowchart'];
  var required = ['Code File URL', 'Model Used', 'Submission ID', 'Submission Status', 'Verdict'];
  if (!first.every(function(name, i) { return actual[i] === name; }) ||
      !(actual[4] === 'Status' || (actual[4] === 'Choose Model' && actual[5] === 'Status')) ||
      !required.every(function(name) { return actual.indexOf(name) >= 0; })) {
    throw new Error('Destination tab has incompatible evaluation headers. Existing data was not changed.');
  }
  return sheet;
}

function openEvaluationRoute_(source, route) {
  try {
    var target = parseEvaluationDestinationUrl_(route.url);
    var book = target.spreadsheetId === source.getId() ? source : SpreadsheetApp.openById(target.spreadsheetId);
    var sheet = book.getSheets().filter(function(item) { return item.getSheetId() === target.sheetId; })[0];
    if (!sheet) throw new Error('The destination tab does not exist.');
    if (book.getId() === source.getId() &&
        [getConfig().sourceResponseSheet, getConfig().metaSheet, EVALUATION_ROUTES_TAB_].indexOf(sheet.getName()) >= 0) {
      throw new Error('Choose a results tab, not a form, Meta, or configuration tab.');
    }
    ensureEvaluationHeaders_(source, sheet);
    route.configSheet.getRange(route.row, 4).setValue('');
    return sheet;
  } catch (error) {
    var message = 'Configured destination failed for ' + route.email + ': ' + error.message;
    route.configSheet.getRange(route.row, 4).setValue(message);
    throw new Error(message);
  }
}

function resolveEvaluationDestination_(source, email) {
  var normalized = String(email || '').trim().toLowerCase();
  var route = getEvaluationRoutes_(source).filter(function(item) { return item.email === normalized; })[0];
  if (route) return openEvaluationRoute_(source, route); // Never silently fall back.
  var cfg = getConfig();
  var common = source.getSheetByName(cfg.masterSheet);
  if (!common) { common = source.insertSheet(cfg.masterSheet); common.appendRow(cfg.masterSheetColumns); }
  return ensureEvaluationHeaders_(source, common);
}

function recordEvaluationRoutingError_(range, error) {
  try {
    range.getSheet().getRange(range.getRow(), 1).setNote('Evaluation error: ' + error.message);
  } catch (noteError) { console.error('Could not save the evaluation error note.'); }
}

/** Record processing failures on the affected result row, without replacing
 * generated code, submission IDs, or previous verdicts. */
function recordEvaluationItemError_(sheet, row, message) {
  var safeMessage = typeof sanitizeEvaluationError_==='function'?sanitizeEvaluationError_(message):String(message).replace(/([?&]key=)[^&\s]+/gi, '$1[redacted]');
  try {
    var statusColumn = getColumnIndexByName(sheet, getConfig().StatusColumnName);
    sheet.getRange(row, statusColumn).setValue('ERROR').setNote(safeMessage);
    if(typeof ensureEvaluationMetadataColumn_==='function'){
      sheet.getRange(row,ensureEvaluationMetadataColumn_(sheet,'Error Message')).setValue(safeMessage);
      sheet.getRange(row,ensureEvaluationMetadataColumn_(sheet,'Evaluation Finished At')).setValue(new Date());
    }
  } catch (error) { console.error('Could not write processing error: ' + safeMessage); }
}

/** Guard against processing a registered user's unfinished common row while
 * their personal destination is unavailable. It must stay pending. */
function isEvaluationDestinationRow_(sheet, row) {
  var source = EVALUATION_CONTEXT_ ? EVALUATION_CONTEXT_.source : SpreadsheetApp.getActiveSpreadsheet();
  try {
    var route = getEvaluationRoutes_(source).filter(function(item) {
      return item.email === String(row[1] || '').trim().toLowerCase();
    })[0];
    if (!route) return sheet.getParent().getId() === source.getId() &&
      sheet.getName() === (PropertiesService.getScriptProperties().getProperty('EVALUATION_SHEET') || CONFIG.masterSheet);
    return evaluationSheetIdentity_(openEvaluationRoute_(source, route)) === evaluationSheetIdentity_(sheet);
  } catch (error) { console.error(error.message); return false; }
}

/** A Drive upload identifies its original Form response even if destination
 * date formatting differs. Model-comparison rows already count as recorded. */
function evaluationResponseKey_(row) {
  var email = String(row[1] || '').trim().toLowerCase();
  var code = String(row[2] || '').match(/\bFCP\d{3}\b/i);
  var url = String(row[3] || '');
  var file = url.match(/[?&]id=([\w-]+)|\/d\/([\w-]+)/);
  return email && code && file ? [email, code[0].toUpperCase(), file[1] || file[2]].join('|') : '';
}

/** Recover Form events that timed out while another execution held the lock.
 * Called only by the locked pipeline. The cursor prevents replaying history. */
function reconcileEvaluationFormResponses_(source, destinations) {
  var responses = source.getSheetByName(getConfig().sourceResponseSheet);
  if (!responses || responses.getLastRow() < 2) return 0;
  var known = {};
  destinations.forEach(function(sheet) {
    sheet.getDataRange().getDisplayValues().slice(1).forEach(function(row) {
      var key = evaluationResponseKey_(row); if (key) known[key] = true;
    });
  });
  var props = PropertiesService.getScriptProperties();
  var cursor = Number(props.getProperty('EVALUATION_RESPONSE_CURSOR') || 0);
  if (!cursor) {
    // Start after the latest response already represented by an evaluation.
    // Do not import unrelated historical Form rows in a copied workbook.
    for (var i = 2; i <= responses.getLastRow(); i++) {
      var item = extractFormSubmissionEventData_({range: responses.getRange(i, 1)});
      if (known[evaluationResponseKey_([item.timestamp, item.email, item.problemCode, item.flowchartUrl])]) cursor = i;
    }
    if (!cursor) cursor = responses.getLastRow();
    props.setProperty('EVALUATION_RESPONSE_CURSOR', String(cursor));
  }
  var recovered = 0;
  for (var rowNumber = cursor + 1; rowNumber <= responses.getLastRow(); rowNumber++) {
    try {
      var item = extractFormSubmissionEventData_({range: responses.getRange(rowNumber, 1)});
      var key = evaluationResponseKey_([item.timestamp, item.email, item.problemCode, item.flowchartUrl]);
      if (!key) throw new Error('Missing email, FCP code, or flowchart upload.');
      if (!known[key]) {
        var target = resolveEvaluationDestination_(source, item.email);
        if(typeof appendEvaluationFormRow_==='function')appendEvaluationFormRow_(source,target,item);
        else{
          var result = createMasterSheetRow(item);
          while (result.length < target.getLastColumn()) result.push('');
          target.appendRow(result);
        }
        SpreadsheetApp.flush();
        known[key] = true;
        recovered++;
      }
      props.setProperty('EVALUATION_RESPONSE_CURSOR', String(rowNumber));
    } catch (error) {
      recordEvaluationRoutingError_(responses.getRange(rowNumber, 1), error);
      throw error; // Keep this response pending; never skip or redirect it.
    }
  }
  return recovered;
}

/** Runs common and registered destinations under one lock. Each destination
 * uses the same shared model. A broken destination does not redirect its data. */
function runEvaluationPipeline() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return 'Another evaluation pipeline is running.';
  var previous = EVALUATION_CONTEXT_;
  var errors = [];
  try {
    var source = SpreadsheetApp.getActiveSpreadsheet();
    if(typeof ensureEvaluationModelSelectionTrigger_==='function')ensureEvaluationModelSelectionTrigger_(source);
    var destinations = [];
    var commonName = getConfig().masterSheet;
    var common = source.getSheetByName(commonName);
    if (common) destinations.push(common);
    getEvaluationRoutes_(source).forEach(function(route) {
      try { destinations.push(openEvaluationRoute_(source, route)); }
      catch (error) { errors.push(error.message); }
    });
    try { reconcileEvaluationFormResponses_(source, destinations); }
    catch (error) { errors.push('Form response recovery: ' + error.message); }
    var seen = {};
    destinations.forEach(function(sheet) {
      var identity = evaluationSheetIdentity_(sheet);
      if (seen[identity]) return;
      seen[identity] = true;
      try {
        EVALUATION_CONTEXT_ = {source: source, sheet: sheet};
        if(typeof collectEvaluationModelChoices_==='function')collectEvaluationModelChoices_(source,sheet);
        var generation = processGeminiIndividually();
        var failures = String(generation || '').match(/, (\d+) failed$/);
        if (failures && Number(failures[1])) errors.push(sheet.getName() + ': ' + generation);
        triggerDomJudgeProcessing();
        triggerVerdictPolling();
      } catch (error) { errors.push(sheet.getName() + ': ' + error.message); }
      finally { EVALUATION_CONTEXT_ = previous; }
    });
    if (errors.length) throw new Error(errors.join('\n'));
    return 'Evaluation pipeline finished.';
  } finally { EVALUATION_CONTEXT_ = previous; lock.releaseLock(); }
}

/** One-time setup. Future form submissions run automatically. */
function installEvaluationTrigger() {
  var cfg = getConfig();
  var apiKey = cfg.evaluationProvider === 'openai' ? getOpenAIApiKey() : getGeminiApiKey();
  if (!apiKey) {
    throw new Error((cfg.evaluationProvider === 'openai' ? 'OPENAI_API_KEY' : 'GEMINI_API_KEY') + ' is missing.');
  }
  getConfiguredDomjudge_();
  installFormSubmissionTrigger();
  ensureEvaluationPipelineTrigger_();
  return 'Automatic evaluation is enabled. No manual run is needed for each form.';
}

/** Also called by the authorized form-submit trigger, so a renamed personal
 * timer is replaced automatically when the next real form response arrives. */
function ensureEvaluationPipelineTrigger_() {
  var handlers = ['runEvaluationPipeline', 'runCopiedFormPipeline'];
  var installed = false;
  ScriptApp.getProjectTriggers().forEach(function(trigger) {
    var handler = trigger.getHandlerFunction();
    if (handlers.indexOf(handler) >= 0) installed = true;
    else if (/^run[A-Z][a-z]+EvaluationPipeline$/.test(handler)) ScriptApp.deleteTrigger(trigger);
  });
  if (!installed) ScriptApp.newTrigger('runEvaluationPipeline').timeBased().everyMinutes(5).create();
}
