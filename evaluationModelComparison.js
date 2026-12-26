/** Build fresh comparison rows without changing any saved baseline record. */
function buildEvaluationModelReruns_(headers, rows, model) {
  var extra = ['Requested Model', 'Baseline Model', 'Baseline Submission ID', 'Baseline Verdict', 'Baseline Code URL'];
  var allHeaders = headers.slice();
  extra.forEach(function(name) { if (allHeaders.indexOf(name) < 0) allHeaders.push(name); });
  function index(name) {
    var column = allHeaders.indexOf(name);
    if (column < 0) throw new Error('Missing evaluation column: ' + name);
    return column;
  }
  var status = index('Status'), usedModel = index('Model Used'), submission = index('Submission ID');
  var code = index('Code File URL'), verdict = index('Verdict');
  var requested = index('Requested Model'), baseline = index('Baseline Submission ID');
  var seen = {}, queued = [];
  rows.forEach(function(row) {
    if (String(row[requested]) === model && row[baseline]) seen[String(row[baseline])] = true;
  });
  rows.forEach(function(row) {
    var oldModel = String(row[usedModel] || '');
    var id = String(row[submission] || '');
    if (String(row[status]) !== 'VERDICT_READY' || !oldModel || oldModel.indexOf(model) === 0 || !id || seen[id]) return;
    var result = allHeaders.map(function() { return ''; });
    for (var i = 0; i < 4; i++) result[i] = row[i];
    result[status] = 'NEW';
    result[requested] = model;
    result[index('Baseline Model')] = oldModel;
    result[baseline] = id;
    result[index('Baseline Verdict')] = row[verdict] || '';
    result[index('Baseline Code URL')] = row[code] || '';
    queued.push(result);
    seen[id] = true;
  });
  return {headers: allHeaders, rows: queued};
}

/** Optional: queue completed rows from the currently open results tab. */
function queueEvaluationModelComparison() {
  var source = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = source.getActiveSheet();
  var allowed = [source.getSheetByName(getConfig().masterSheet)];
  getEvaluationRoutes_(source).forEach(function(route) { allowed.push(openEvaluationRoute_(source, route)); });
  if (!allowed.some(function(item) { return item && evaluationSheetIdentity_(item) === evaluationSheetIdentity_(sheet); })) {
    throw new Error('Open the common or a registered results tab first.');
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var data = sheet.getDataRange().getValues();
    var result = buildEvaluationModelReruns_(data[0], data.slice(1), getConfig().geminiModel);
    if (result.headers.length > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), result.headers.length - sheet.getMaxColumns());
    sheet.getRange(1, 1, 1, result.headers.length).setValues([result.headers]);
    if (result.rows.length) sheet.getRange(sheet.getLastRow() + 1, 1, result.rows.length, result.headers.length).setValues(result.rows);
    return result.rows.length + ' comparison rows queued. Baseline records are unchanged.';
  } finally { lock.releaseLock(); }
}
