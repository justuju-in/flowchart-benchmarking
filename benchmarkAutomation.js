const BENCHMARK_AUTOMATION_PROPERTY = 'BENCHMARK_AUTOMATION';
const BENCHMARK_VERDICT_WAIT_MS = 2 * 60 * 60 * 1000;

function benchmarkAutomationSpreadsheetId_() {
  return typeof getBenchmarkSpreadsheetId_ === 'function'
    ? getBenchmarkSpreadsheetId_()
    : BENCHMARK_SPREADSHEET_ID;
}

function withBenchmarkLock_(action) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    return action();
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}

function benchmarkAutomationState_(properties) {
  return JSON.parse(properties.getProperty(BENCHMARK_AUTOMATION_PROPERTY) || 'null');
}

function withManualBenchmarkAction_(runId, action) {
  return withBenchmarkLock_(() => {
    const active = benchmarkAutomationState_(PropertiesService.getScriptProperties());
    if (active && (!runId || active.runId === runId)) {
      throw new Error('Stop automatic processing before manually processing ' + active.runId + '.');
    }
    return action();
  });
}

function startAutomaticBenchmarkFromMenu() {
  const runId = promptBenchmarkRunId_('process automatically');
  if (runId) SpreadsheetApp.getUi().alert(startBenchmarkAutomation_(runId));
}

function stopAutomaticBenchmarkFromMenu() {
  const message = withBenchmarkLock_(() => {
    const properties = PropertiesService.getScriptProperties();
    const active = benchmarkAutomationState_(properties);
    if (!active) return 'There is no active automatic benchmark run.';
    finishBenchmarkAutomation_(properties, active.triggerId);
    return active.runId + ' automatic processing stopped. Start the same Run ID to resume.';
  });
  SpreadsheetApp.getUi().alert(message);
}

function startBenchmarkAutomation_(runId) {
  return withBenchmarkLock_(() => {
    const properties = PropertiesService.getScriptProperties();
    // A menu action runs in the bound spreadsheet, so pin that spreadsheet
    // before creating the time-based trigger (which has no active UI).
    const activeSpreadsheet = SpreadsheetApp.getActiveSpreadsheet
      ? SpreadsheetApp.getActiveSpreadsheet()
      : null;
    if (activeSpreadsheet && !properties.getProperty('BENCHMARK_SPREADSHEET_ID')) {
      properties.setProperty('BENCHMARK_SPREADSHEET_ID', activeSpreadsheet.getId());
    }
    const active = benchmarkAutomationState_(properties);
    if (active) throw new Error(active.runId + ' is already processing automatically.');

    const ss = SpreadsheetApp.openById(benchmarkAutomationSpreadsheetId_());
    const items = benchmarkAutomationItems_(ss.getSheetByName('BenchmarkResults'), runId);
    if (!items.some(item => isBenchmarkAutomationPending_(item.status))) {
      throw new Error(runId + ' has no pending items. Create and queue the run first.');
    }
    validateBenchmarkRun(runId);

    const trigger = ScriptApp.newTrigger('benchmarkAutomationTick').timeBased().everyMinutes(1).create();
    const triggerId = trigger.getUniqueId();
    try {
      properties.setProperty(BENCHMARK_AUTOMATION_PROPERTY, JSON.stringify({runId, triggerId}));
    } catch (error) {
      ScriptApp.deleteTrigger(trigger);
      throw error;
    }
    return runId + ' scheduled for automatic processing.';
  });
}

function benchmarkAutomationItems_(sheet, runId) {
  return sheet.getDataRange().getValues().slice(1).flatMap((row, index) =>
    String(row[0]).trim() === runId ? [{row: index + 2, status: String(row[9]).trim()}] : []);
}

function isBenchmarkAutomationPending_(status) {
  return /^(QUEUED|GENERATING|GENERATED|SUBMITTING|JUDGE_SUBMITTED)$/.test(status);
}

function deleteBenchmarkAutomationTrigger_(triggerId) {
  const trigger = ScriptApp.getProjectTriggers().find(candidate =>
    candidate.getHandlerFunction() === 'benchmarkAutomationTick' && candidate.getUniqueId() === triggerId);
  if (trigger) ScriptApp.deleteTrigger(trigger);
}

function finishBenchmarkAutomation_(properties, triggerId) {
  properties.deleteProperty(BENCHMARK_AUTOMATION_PROPERTY);
  deleteBenchmarkAutomationTrigger_(triggerId);
}

function markBenchmarkAutomationError_(sheet, item, message, status = 'AUTOMATION_REVIEW_ERROR') {
  sheet.getRange(item.row, 18).setValue(message);
  sheet.getRange(item.row, 10).setValue(status);
}

/** Advances one external operation per scheduled execution. */
function benchmarkAutomationTick(event) {
  const triggerId = event && String(event.triggerUid || '');
  if (!triggerId) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) return;

  try {
    const properties = PropertiesService.getScriptProperties();
    const active = benchmarkAutomationState_(properties);
    if (!active || active.triggerId !== triggerId) {
      deleteBenchmarkAutomationTrigger_(triggerId);
      return;
    }

    const ss = SpreadsheetApp.openById(benchmarkAutomationSpreadsheetId_());
    const sheet = ss.getSheetByName('BenchmarkResults');
    const items = benchmarkAutomationItems_(sheet, active.runId);
    if (items.some(item => /^(QUEUED|GENERATED|GENERATING|SUBMITTING)$/.test(item.status))) {
      try { assertBenchmarkRunFresh_(ss, active.runId); }
      catch(error) {
        recordBenchmarkRuntimeIssue_(ss,active.runId,String(error.message || error));
        finishBenchmarkAutomation_(properties,triggerId);
        return; // Preserve legacy items and existing submission IDs.
      }
    }
    const interrupted = items.filter(item => /^(GENERATING|SUBMITTING)$/.test(item.status));
    for (const item of interrupted) {
      markBenchmarkAutomationError_(sheet, item,
        'The previous execution ended during ' + item.status + '. Check Drive or DOMjudge before retrying.');
    }

    const action = items.find(item => item.status === 'GENERATED') ||
      items.find(item => item.status === 'QUEUED');
    if (action) {
      try {
        if (action.status === 'GENERATED') submitOneBenchmarkItem_(active.runId);
        else generateOneBenchmarkItem_(active.runId);
      } catch (error) {
        // The existing processing functions record errors on the item.
        console.warn(String(error.message || error));
      }
      return;
    }

    const pending = items.filter(item => item.status === 'JUDGE_SUBMITTED');
    if (pending.length) {
      const item = pending.find(candidate => candidate.row > (active.lastPolledRow || 0)) || pending[0];
      active.lastPolledRow = item.row;
      // Per-item timestamps are stored in the result row, so pause/resume and
      // large runs never share or reset a run-wide verdict deadline.
      const startedColumn = ensureEvaluationMetadataColumn_(sheet, 'Poll Started At');
      const lastColumn = ensureEvaluationMetadataColumn_(sheet, 'Last Poll At');
      const attemptsColumn = ensureEvaluationMetadataColumn_(sheet, 'Poll Attempts');
      const current = sheet.getDataRange().getValues()[item.row - 1];
      const startedAt = current[startedColumn - 1] ? new Date(current[startedColumn - 1]).getTime() : Date.now();
      if (!Number.isFinite(startedAt)) throw new Error('Invalid saved polling timestamp; review this result row.');
      if (!current[startedColumn - 1]) sheet.getRange(item.row, startedColumn).setValue(new Date(startedAt));
      sheet.getRange(item.row, lastColumn).setValue(new Date());
      sheet.getRange(item.row, attemptsColumn).setValue(Number(current[attemptsColumn - 1] || 0) + 1);
      properties.setProperty(BENCHMARK_AUTOMATION_PROPERTY, JSON.stringify(active));
      try {
        // Always check once before declaring timeout; an available final verdict
        // must not be discarded merely because the scheduler was delayed.
        pollOneBenchmarkVerdict_(active.runId, item.row);
        const latest = sheet.getDataRange().getValues()[item.row - 1];
        if (String(latest[9]) === 'JUDGE_SUBMITTED' && Date.now() - startedAt >= BENCHMARK_VERDICT_WAIT_MS) {
          markBenchmarkAutomationError_(sheet, item,
            'No verdict after this item polling window. Keep its existing submission ID and review DOMjudge.', 'VERDICT_TIMEOUT_ERROR');
        }
      } catch (error) { console.warn(String(error.message || error)); }
      refreshBenchmarkRunStatus_(ss, active.runId);
      if (benchmarkAutomationItems_(sheet, active.runId).some(item => isBenchmarkAutomationPending_(item.status))) return;
    }

    refreshBenchmarkRunStatus_(ss, active.runId);
    finishBenchmarkAutomation_(properties, triggerId);
    refreshBenchmarkDashboard();
  } finally {
    try {
      SpreadsheetApp.flush();
    } finally {
      lock.releaseLock();
    }
  }
}
