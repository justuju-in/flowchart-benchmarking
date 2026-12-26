const BENCHMARK_PILOT_TAB = 'BenchmarkPilotV1';
const BENCHMARK_PILOT_SIZE = 5;
const BENCHMARK_SPREADSHEET_ID = '1U-FahEyZvmMa5Y2uaLmoBUDL-q-Zqp14ss2fYqFwWU4';

/** Lets each copied, bound Apps Script use its own benchmark spreadsheet. */
function getBenchmarkSpreadsheetId_() {
  const configured = typeof PropertiesService !== 'undefined'
    ? PropertiesService.getScriptProperties().getProperty('BENCHMARK_SPREADSHEET_ID')
    : '';
  if (configured) return configured;
  const active = SpreadsheetApp.getActiveSpreadsheet
    ? SpreadsheetApp.getActiveSpreadsheet()
    : null;
  return active ? active.getId() : BENCHMARK_SPREADSHEET_ID;
}

/** One-time setup for a copied benchmark Apps Script project. */
function configureBenchmarkSpreadsheet(spreadsheetId) {
  const value = String(spreadsheetId || '').trim();
  if (!/^[A-Za-z0-9_-]{20,}$/.test(value)) {
    throw new Error('Provide a valid Google Sheets spreadsheet ID.');
  }
  PropertiesService.getScriptProperties().setProperty('BENCHMARK_SPREADSHEET_ID', value);
  return `Benchmark spreadsheet configured: ${value}`;
}

function createFixedBenchmarkPilot() {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.openById(getBenchmarkSpreadsheetId_());
    const existing = ss.getSheetByName(BENCHMARK_PILOT_TAB);
    if (existing && existing.getLastRow()) {
      return BENCHMARK_PILOT_TAB + ' already exists. Select it when starting a benchmark run.';
    }

    const source = ss.getSheetByName('BenchmarkSetA');
    const meta = ss.getSheetByName('Meta');
    if (!source || !meta) throw new Error('BenchmarkSetA and Meta tabs are required.');

    const problemCodes = new Set(meta.getDataRange().getValues().slice(1)
      .filter(row => String(row[1] ?? '').trim())
      .map(row => String(row[0]).trim()));
    const sourceRows = source.getDataRange().getValues();
    const fileIds = new Set();
    const rows = [];
    for (const sourceRow of sourceRows.slice(1)) {
      const problemCode = benchmarkRunProblemCode_(sourceRow[3]);
      const fileId = benchmarkDriveFileId_(sourceRow[4]);
      if (!problemCode || !problemCodes.has(problemCode) || !fileId || fileIds.has(fileId)) continue;
      fileIds.add(fileId);
      const item = sourceRow.slice(0, 7);
      item[3] = problemCode;
      rows.push([...item, fileId]);
      if (rows.length === BENCHMARK_PILOT_SIZE) break;
    }
    if (rows.length !== BENCHMARK_PILOT_SIZE) {
      throw new Error('BenchmarkSetA needs five unique flowcharts with a Meta problem mapping.');
    }

    const pilot = existing || ss.insertSheet(BENCHMARK_PILOT_TAB);
    const headers = [...sourceRows[0].slice(0, 7), 'Flowchart File ID'];
    pilot.getRange(1, 1, rows.length + 1, headers.length).setValues([headers, ...rows]);
    SpreadsheetApp.flush();
    return BENCHMARK_PILOT_TAB + ' created with five flowcharts.';
  } finally {
    lock.releaseLock();
  }
}

function benchmarkRunProblemCode_(value) {
  return benchmarkNormalizeProblemCode_(String(value ?? '').trim().split(/\s+/)[0]);
}

function createBenchmarkRun() {
  return createConfiguredBenchmarkRun(
    'BenchmarkSetA',
    getConfig().geminiModel,
    'medium'
  );
}

/** Creates a run from explicitly selected benchmark settings. */
function createConfiguredBenchmarkRun(setName, model, reasoningLevel, sampleSize) {
  const SET_NAME = String(setName || '').trim();
  const MODEL = String(model || '').trim();
  const REASONING_LEVEL = String(reasoningLevel || '').trim();

  if (SET_NAME !== BENCHMARK_PILOT_TAB && !/^BenchmarkSet[AB]$/.test(SET_NAME)) {
    throw new Error('Choose BenchmarkSetA, BenchmarkSetB, or BenchmarkPilotV1.');
  }
  if (!MODEL || !REASONING_LEVEL) {
    throw new Error('Model and reasoning level are required.');
  }
  const ss = SpreadsheetApp.openById(getBenchmarkSpreadsheetId_());
  const setSheet = ss.getSheetByName(SET_NAME);
  const runsSheet = ss.getSheetByName('BenchmarkRuns');

  if (!setSheet) {
    throw new Error(`${SET_NAME} tab not found.`);
  }

  if (!runsSheet) {
    throw new Error('BenchmarkRuns tab not found.');
  }

  const itemCount = Math.max(0, setSheet.getLastRow() - 1);

  if (itemCount === 0) {
    throw new Error(`${SET_NAME} has no items.`);
  }
  const requestedSize = sampleSize === 'all'
    ? itemCount
    : (sampleSize == null || sampleSize === '' ? BENCHMARK_PILOT_SIZE : Number(sampleSize));
  const SAMPLE_SIZE = SET_NAME === BENCHMARK_PILOT_TAB ? BENCHMARK_PILOT_SIZE : requestedSize;
  if (!Number.isInteger(SAMPLE_SIZE) || SAMPLE_SIZE < 1 || SAMPLE_SIZE > itemCount) {
    throw new Error('Choose a whole number between 1 and ' + itemCount + ', or use the full set.');
  }
  const sampleHeader = runsSheet.getRange(1, 8).getValue();
  if (sampleHeader && sampleHeader !== 'Sample Size') {
    throw new Error('BenchmarkRuns column H is already in use; cannot save sample size safely.');
  }
  if (!sampleHeader) runsSheet.getRange(1, 8).setValue('Sample Size');

  const existingRuns = runsSheet
    .getDataRange()
    .getValues()
    .slice(1)
    .map(row => String(row[0] || ''));

  const highestRunNumber = existingRuns.reduce((highest, runId) => {
    const match = runId.match(/^RUN-(\d+)$/);
    return match ? Math.max(highest, Number(match[1])) : highest;
  }, 0);

  const runId = `RUN-${String(highestRunNumber + 1).padStart(3, '0')}`;

  runsSheet.appendRow([
    runId,
    SET_NAME,
    MODEL,
    REASONING_LEVEL,
    'NEW',
    new Date(),
    '',
    SAMPLE_SIZE
  ]);

  ensureBenchmarkResultsCostColumn_(ss);
  return `${runId} created for the first ${SAMPLE_SIZE} ${SET_NAME} items.`;
}

/** Opens a small dialog so a user can select a set, model and reasoning level. */
function showBenchmarkRunDialog() {
  const html = HtmlService.createHtmlOutput(`
    <style>body{font:14px Arial;padding:16px}label{display:block;margin-top:12px}select,input,button{width:100%;box-sizing:border-box;padding:8px;margin-top:4px}button{margin-top:18px;background:#1a73e8;color:#fff;border:0;border-radius:4px}</style>
    <h3>Start benchmark run</h3>
    <label>Benchmark set<select id="set" onchange="updateSample()"><option>BenchmarkSetA</option><option>BenchmarkSetB</option><option>${BENCHMARK_PILOT_TAB}</option></select></label>
    <label>Model<input id="model" value="gemini-3.1-pro-preview"><small>Use a Gemini model name (for example, gemini-3.1-pro-preview) or an OpenAI model name (for example, gpt-4.1).</small></label>
    <label>Reasoning level<select id="reasoning"><option>low</option><option selected>medium</option><option>high</option></select></label>
    <label>Sample size<input id="sample" type="number" min="1" step="1" value="5"></label>
    <label><input id="full" type="checkbox" style="width:auto" onchange="updateSample()"> Use full set</label>
    <button onclick="start()">Create run</button><p id="message"></p>
    <script>function updateSample(){const sample=document.getElementById('sample');const full=document.getElementById('full');const pilot=document.getElementById('set').value==='${BENCHMARK_PILOT_TAB}';full.disabled=pilot;sample.disabled=pilot||full.checked;if(pilot)sample.value=${BENCHMARK_PILOT_SIZE};}function start(){const b=document.querySelector('button');b.disabled=true;google.script.run.withSuccessHandler(r=>{document.getElementById('message').textContent=r;b.disabled=false;}).withFailureHandler(e=>{document.getElementById('message').textContent=e.message;b.disabled=false;}).createConfiguredBenchmarkRun(document.getElementById('set').value,document.getElementById('model').value,document.getElementById('reasoning').value,document.getElementById('full').checked?'all':document.getElementById('sample').value);}</script>`)
    .setWidth(360).setHeight(390);
  SpreadsheetApp.getUi().showModalDialog(html, 'Start benchmark run');
}

function ensureBenchmarkResultsCostColumn_(ss) {
  const sheet = ss.getSheetByName('BenchmarkResults');
  if (!sheet) return;
  const headerCell = sheet.getRange(1, 19);
  if (!headerCell.getValue()) headerCell.setValue('Estimated Cost (USD)');
}

/** Add review fields without changing existing result columns or review data. */
function addBenchmarkReviewFields() {
  const ss = SpreadsheetApp.openById(getBenchmarkSpreadsheetId_());
  const sheet = ss.getSheetByName('BenchmarkResults');
  if (!sheet) throw new Error('BenchmarkResults tab not found.');
  const required = ['Reviewer', 'Review Comment', 'Review Decision', 'Review Reason'];
  const lastColumn = sheet.getLastColumn();
  const headers = lastColumn ? sheet.getRange(1, 1, 1, lastColumn).getValues()[0] : [];
  const missing = required.filter(name => !headers.some(header => String(header).trim().toLowerCase() === name.toLowerCase()));
  if (!missing.length) return 'Manual review fields already exist in BenchmarkResults.';
  const extraColumns = lastColumn + missing.length - sheet.getMaxColumns();
  if (extraColumns > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), extraColumns);
  sheet.getRange(1, lastColumn + 1, 1, missing.length).setValues([missing]);
  return 'Added manual review fields to BenchmarkResults: ' + missing.join(', ');
}

/** Build a snapshot, leaving previous reports and result rows untouched. */
function buildBenchmarkDashboardRows_(runs, results) {
  const headers = ['Run ID', 'Set', 'Model', 'Reasoning', 'Run Status', 'Items', 'AC', 'WA', 'Pending', 'Errors', 'Total Tokens', 'Known Cost (USD)', 'Items Without Cost', 'Generation Time (ms)'];
  const output = [headers];
  const grouped = {};
  results.slice(1).forEach(row => {
    const id = String(row[0] || '').trim();
    if (id) {
      if (!grouped[id]) grouped[id] = [];
      grouped[id].push(row);
    }
  });
  runs.slice(1).forEach(run => {
    const id = String(run[0] || '').trim();
    if (!id) return;
    const items = grouped[id] || [];
    let ac = 0, wa = 0, pending = 0, errors = 0, tokens = 0, cost = 0, noCost = 0, time = 0;
    items.forEach(item => {
      const status = String(item[9] || '').toUpperCase();
      const verdict = String(item[12] || '').trim().toUpperCase();
      if (verdict === 'AC' || verdict === 'ACCEPTED' || verdict === 'CORRECT') ac++;
      if (verdict === 'WA' || verdict === 'WRONG ANSWER') wa++;
      if (status.includes('ERROR') || status === 'FAILED') errors++;
      else if (!verdict) pending++;
      tokens += Number(item[15]) || 0;
      time += Number(item[16]) || 0;
      if (item[18] === '' || item[18] == null || !Number.isFinite(Number(item[18]))) noCost++;
      else cost += Number(item[18]);
    });
    output.push([id, run[1] || '', run[2] || '', run[3] || '', run[4] || '', items.length, ac, wa, pending, errors, tokens, noCost === items.length ? '' : cost, noCost, time]);
  });
  return output;
}

function createBenchmarkDashboardSnapshot() {
  const ss = SpreadsheetApp.openById(getBenchmarkSpreadsheetId_());
  const runs = ss.getSheetByName('BenchmarkRuns');
  const results = ss.getSheetByName('BenchmarkResults');
  if (!runs || !results) throw new Error('BenchmarkRuns or BenchmarkResults tab not found.');
  const rows = buildBenchmarkDashboardRows_(runs.getDataRange().getValues(), results.getDataRange().getValues());
  let name = 'BenchmarkDashboard', suffix = 1;
  while (ss.getSheetByName(name)) name = 'BenchmarkDashboard_' + (++suffix);
  const dashboard = ss.insertSheet(name);
  dashboard.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  dashboard.setFrozenRows(1);
  ss.setActiveSheet(dashboard);
  return name + ' created.';
}

function benchmarkRowsToCsv_(rows) {
  return rows.map(row => row.map(value => {
    let text = value == null ? '' : value instanceof Date ? value.toISOString() : String(value);
    if (/^[\s\t\r]*[=+@-]/.test(text)) text = "'" + text;
    return '"' + text.replace(/"/g, '""') + '"';
  }).join(',')).join('\r\n');
}

/** Download the selected dashboard or comparison without creating Drive files. */
function downloadBenchmarkReportCsv() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const name = sheet.getName();
  if (!/^Benchmark(Dashboard(?:_\d+)?|Comparison_[A-Za-z0-9_-]+)$/.test(name)) {
    throw new Error('Open a BenchmarkDashboard or BenchmarkComparison sheet first.');
  }
  const csv = benchmarkRowsToCsv_(sheet.getDataRange().getDisplayValues());
  const payload = JSON.stringify(csv).replace(/</g, '\\u003c');
  const filename = JSON.stringify(name + '.csv');
  const html = '<p>Your report is ready.</p><button id="download">Download CSV</button><script>document.getElementById("download").onclick=function(){var a=document.createElement("a");a.href=URL.createObjectURL(new Blob(["\\ufeff",' + payload + '],{type:"text/csv;charset=utf-8"}));a.download=' + filename + ';a.click();setTimeout(function(){URL.revokeObjectURL(a.href)},1000)};</script>';
  SpreadsheetApp.getUi().showModalDialog(HtmlService.createHtmlOutput(html).setWidth(350).setHeight(130), 'Download benchmark report');
}

function getBenchmarkEstimatedCost_(ss, model, usage) {
  const pricingSheet = ss.getSheetByName('ModelPricing');
  if (!pricingSheet) return '';
  const priceRows = pricingSheet.getDataRange().getValues().slice(1);
  const price = priceRows.find(row => String(row[0]).trim() === String(model).trim());
  if (!price) return '';

  const inputRate = Number(price[1]);
  const outputRate = Number(price[2]);
  if (!Number.isFinite(inputRate) || !Number.isFinite(outputRate)) return '';
  const inputTokens = Number(usage.promptTokenCount || 0);
  const outputTokens = Number(usage.candidatesTokenCount || 0) + Number(usage.thoughtsTokenCount || 0);
  return Number(((inputTokens * inputRate + outputTokens * outputRate) / 1000000).toFixed(9));
}
function queueBenchmarkRun() {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const runsSheet = ss.getSheetByName('BenchmarkRuns');
  const resultsSheet = ss.getSheetByName('BenchmarkResults');

  if (!runsSheet || !resultsSheet) {
    throw new Error('BenchmarkRuns or BenchmarkResults tab not found.');
  }

  // Latest NEW run find karo.
  const runValues = runsSheet.getDataRange().getValues();
  let runRow = -1;

  for (let i = runValues.length - 1; i >= 1; i--) {
    if (String(runValues[i][4]).trim() === 'NEW') {
      runRow = i + 1;
      break;
    }
  }

  if (runRow === -1) {
    throw new Error('No NEW benchmark run found.');
  }

  const run = runValues[runRow - 1];
  const runId = run[0];
  const setName = run[1];
  const model = run[2];
  const reasoningLevel = run[3];

  const setSheet = ss.getSheetByName(setName);
  if (!setSheet) {
    throw new Error(`${setName} tab not found.`);
  }

  // Same run ko dobara queue hone se roko.
  const resultLastRow = resultsSheet.getLastRow();
  if (resultLastRow > 1) {
    const existingRunIds = resultsSheet
      .getRange(2, 1, resultLastRow - 1, 1)
      .getValues()
      .flat();

    if (existingRunIds.includes(runId)) {
      throw new Error(`${runId} is already queued.`);
    }
  }

  const setValues = setSheet.getDataRange().getValues();
  if (setValues.length < 2) {
    throw new Error(`${setName} has no benchmark items.`);
  }

  const requestedSize = run[7] === '' || run[7] == null ? setValues.length - 1 : Number(run[7]);
  if (!Number.isInteger(requestedSize) || requestedSize < 1 || requestedSize > setValues.length - 1) {
    throw new Error('Invalid or unavailable sample size for this run.');
  }
  const items = setValues.slice(1, requestedSize + 1);

  const queuedRows = items.map((item, index) => [
    runId,               // Run ID
    setName,             // Set Name
    index + 2,           // Item row in the selected set
    benchmarkRunProblemCode_(item[3]) || item[3],             // Problem ID
    item[4],             // Flowchart URL
    item[5],             // Baseline Submission ID
    item[6],             // Baseline Verdict
    model,               // Model
    reasoningLevel,      // Reasoning Level
    'QUEUED',            // Status
    '', '', '', '', '', '', '', '' // actual result fields abhi blank
  ]);

  const firstResultRow = resultLastRow + 1;
  const lastResultRow = resultLastRow + queuedRows.length;
  const resultCapacity = resultsSheet.getMaxRows();
  if (lastResultRow > resultCapacity) {
    resultsSheet.insertRowsAfter(resultCapacity, lastResultRow - resultCapacity);
  }
  resultsSheet
    .getRange(firstResultRow, 1, queuedRows.length, queuedRows[0].length)
    .setValues(queuedRows);

  // BenchmarkRuns mein status update.
  runsSheet.getRange(runRow, 5).setValue('QUEUED');

  return `${runId} queued with ${queuedRows.length} items.`;
}
/** Infer the provider from the model selected for this benchmark run. */
function benchmarkProviderForModel_(model) {
  const normalized = String(model || '').trim().toLowerCase();
  if (normalized.indexOf('gemini') === 0) return 'gemini';
  if (normalized.indexOf('gpt-') === 0 || normalized.indexOf('o1') === 0 || normalized.indexOf('o3') === 0 || normalized.indexOf('o4') === 0) return 'openai';
  throw new Error('Use a Gemini model name (gemini-...) or an OpenAI model name (gpt-..., o1, o3, or o4).');
}

function generateBenchmarkCode(fileId, model, reasoningLevel) {
  if (benchmarkProviderForModel_(model) === 'openai') {
    const openaiResult = processOpenAIImageRequest(fileId, getPrompt(), 0, model);
    if (!openaiResult) throw new Error('OpenAI returned no generated code.');
    const metadata = openaiResult.metadata || {};
    return {
      code: openaiResult.content,
      responseTimeMs: metadata.responseTime || 0,
      // Preserve the benchmark result schema, which is provider-neutral.
      usage: {
        promptTokenCount: metadata.inputTokens || 0,
        candidatesTokenCount: metadata.outputTokens || 0,
        totalTokenCount: metadata.totalTokens || 0,
        thoughtsTokenCount: metadata.thoughtsTokenCount || 0
      }
    };
  }

  const apiKey = getGeminiApiKey();

  if (!apiKey) {
    throw new Error('GEMINI_API_KEY is missing.');
  }

  const file = DriveApp.getFileById(fileId);
  const blob = file.getBlob();
  const startTime = new Date().getTime();

  const payload = {
    contents: [{
      parts: [
        {
          inline_data: {
            mime_type: blob.getContentType(),
            data: Utilities.base64Encode(blob.getBytes())
          }
        },
        { text: getPrompt() }
      ]
    }],
    generationConfig: {
      temperature: 0,
      thinkingConfig: {
        thinkingLevel: reasoningLevel
      }
    }
  };

  const url =
    'https://generativelanguage.googleapis.com/v1beta/models/' +
    model +
    ':generateContent?key=' +
    apiKey;

  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });

  const responseTimeMs = new Date().getTime() - startTime;

  if (response.getResponseCode() !== 200) {
    throw new Error('Gemini error: ' + response.getContentText());
  }

  const json = JSON.parse(response.getContentText());
  const text = json.candidates?.[0]?.content?.parts?.find(
    part => typeof part.text === 'string'
  )?.text;

  if (!text) {
    throw new Error('Gemini returned no generated code.');
  }

  return {
    code: cleanCodeBlock(text),
    responseTimeMs: responseTimeMs,
    usage: json.usageMetadata || {}
  };
}
function getBenchmarkProblemId(ss, problemCode) {
  const metaSheet = ss.getSheetByName('Meta');

  if (!metaSheet) {
    throw new Error('Meta tab not found.');
  }

  const metaRows = metaSheet.getDataRange().getValues();

  for (let i = 1; i < metaRows.length; i++) {
    if (String(metaRows[i][0]).trim() === problemCode) {
      return metaRows[i][1];
    }
  }

  throw new Error(`Problem ID not found in Meta for ${problemCode}.`);
}

/**
 * Keep benchmark submissions on the same DOMjudge path as evaluation.
 * Meta provides the internal ID, while oldjudge expects the public FCP code.
 */
function getBenchmarkSubmissionProblemId_(ss, problemCode) {
  const internalId = getBenchmarkProblemId(ss, problemCode);
  return getDomjudgeProblemIdentifier_(problemCode, internalId, getConfig());
}


function processOneBenchmarkItem() {
  return withManualBenchmarkAction_(null, () => processOneBenchmarkItem_());
}

function processOneBenchmarkItem_() {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  const runsSheet = ss.getSheetByName('BenchmarkRuns');

  const rows = resultsSheet.getDataRange().getValues();

  // First QUEUED item find karo.
  let rowNumber = -1;

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][9]).trim() === 'QUEUED') {
      rowNumber = i + 1;
      break;
    }
  }

  if (rowNumber === -1) {
    throw new Error('No QUEUED benchmark item found.');
  }

  const item = rows[rowNumber - 1];
  const runId = item[0];
  const problemText = item[3];
  const flowchartUrl = item[4];
  const model = item[7];
  const reasoningLevel = item[8];
  const problemCode = String(problemText).split(' ')[0].trim();

  // Status = PROCESSING
  resultsSheet.getRange(rowNumber, 10).setValue('PROCESSING');

  try {
    const fileId = getFileIdFromUrl(flowchartUrl);

    if (!fileId) {
      throw new Error('Invalid Flowchart URL.');
    }

    const geminiResult = generateBenchmarkCode(
      fileId,
      model,
      reasoningLevel
    );

    const codeUrl = saveCodeToDrive(
      new Date(),
      'benchmark',
      problemCode,
      geminiResult.code
    );

    if (!codeUrl) {
      throw new Error('Generated code could not be saved to Drive.');
    }

    const domjudgeProblemId = getBenchmarkSubmissionProblemId_(ss, problemCode);
    const submissionId = submitToDomjudge(
      geminiResult.code,
      domjudgeProblemId
    );

    if (!submissionId) {
      throw new Error('DOMjudge submission failed.');
    }

    const usage = geminiResult.usage;
    const estimatedCost = getBenchmarkEstimatedCost_(ss, model, usage);
    ensureBenchmarkResultsCostColumn_(ss);

    // Result row update
    resultsSheet.getRange(rowNumber, 11, 1, 7).setValues([[
      codeUrl,                                    // K Generated Code URL
      submissionId,                               // L DOMjudge Submission ID
      '',                                         // M New Verdict (polling ke baad)
      usage.promptTokenCount || 0,                // N Input Tokens
      usage.candidatesTokenCount || 0,            // O Output Tokens
      usage.totalTokenCount || 0,                 // P Total Tokens
      geminiResult.responseTimeMs                 // Q Response Time
    ]]);

    resultsSheet.getRange(rowNumber, 10)
      .setValue('JUDGE_SUBMITTED');
    resultsSheet.getRange(rowNumber, 19).setValue(estimatedCost);

    // Run ko RUNNING mark karo.
    const runRows = runsSheet.getDataRange().getValues();

    for (let i = 1; i < runRows.length; i++) {
      if (runRows[i][0] === runId) {
        runsSheet.getRange(i + 1, 5).setValue('RUNNING');
        break;
      }
    }

    return `${runId}: ${problemCode} submitted to DOMjudge.`;

  } catch (error) {
    resultsSheet.getRange(rowNumber, 10).setValue('ERROR');
    resultsSheet.getRange(rowNumber, 18)
      .setValue(String(error.message || error));

    throw error;
  }
}
function generateOneBenchmarkItem(targetRunId) {
  return withManualBenchmarkAction_(targetRunId, () => generateOneBenchmarkItem_(targetRunId));
}

function generateOneBenchmarkItem_(targetRunId) {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  const runsSheet = ss.getSheetByName('BenchmarkRuns');

  if (!resultsSheet || !runsSheet) {
    throw new Error('BenchmarkResults or BenchmarkRuns tab not found.');
  }

  const rows = resultsSheet.getDataRange().getValues();
  let rowNumber = -1;

  // Sirf pehla QUEUED item generate hoga.
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][9]).trim() === 'QUEUED' &&
        (!targetRunId || String(rows[i][0]).trim() === String(targetRunId).trim())) {
      rowNumber = i + 1;
      break;
    }
  }

  if (rowNumber === -1) {
    throw new Error(targetRunId ? `No QUEUED benchmark item found for ${targetRunId}.` : 'No QUEUED benchmark item found.');
  }

  const item = rows[rowNumber - 1];
  const runId = item[0];
  const problemText = item[3];
  const flowchartUrl = item[4];
  const model = item[7];
  const reasoningLevel = item[8];
  const problemCode = String(problemText).split(' ')[0].trim();

  resultsSheet.getRange(rowNumber, 10).setValue('GENERATING');
  SpreadsheetApp.flush();

  try {
    const fileId = getFileIdFromUrl(flowchartUrl);

    if (!fileId) {
      throw new Error('Invalid Flowchart URL.');
    }

    const geminiResult = generateBenchmarkCode(
      fileId,
      model,
      reasoningLevel
    );

    const codeUrl = saveCodeToDrive(
      new Date(),
      'benchmark',
      problemCode,
      geminiResult.code
    );

    if (!codeUrl) {
      throw new Error('Generated code could not be saved to Drive.');
    }

    const usage = geminiResult.usage;
    const estimatedCost = getBenchmarkEstimatedCost_(ss, model, usage);
    ensureBenchmarkResultsCostColumn_(ss);

    // K–Q: generated code aur Gemini details save hongi.
    resultsSheet.getRange(rowNumber, 11, 1, 7).setValues([[
      codeUrl,
      '',
      '',
      usage.promptTokenCount || 0,
      usage.candidatesTokenCount || 0,
      usage.totalTokenCount || 0,
      geminiResult.responseTimeMs
    ]]);

    resultsSheet.getRange(rowNumber, 10).setValue('GENERATED');
    resultsSheet.getRange(rowNumber, 18).setValue('');
    resultsSheet.getRange(rowNumber, 19).setValue(estimatedCost);

    // Parent run ko RUNNING mark karo.
    const runRows = runsSheet.getDataRange().getValues();
    for (let i = 1; i < runRows.length; i++) {
      if (String(runRows[i][0]) === String(runId)) {
        runsSheet.getRange(i + 1, 5).setValue('RUNNING');
        break;
      }
    }

    return `${runId}: ${problemCode} code generated and saved.`;

  } catch (error) {
    resultsSheet.getRange(rowNumber, 10).setValue('GENERATION_ERROR');
    resultsSheet.getRange(rowNumber, 18)
      .setValue(String(error.message || error));

    throw error;
  }
}
function submitOneBenchmarkItem(targetRunId) {
  return withManualBenchmarkAction_(targetRunId, () => submitOneBenchmarkItem_(targetRunId));
}

function submitOneBenchmarkItem_(targetRunId) {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  const rows = resultsSheet.getDataRange().getValues();
  let rowNumber = -1;

  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][9]).trim() === 'GENERATED' &&
        (!targetRunId || String(rows[i][0]).trim() === String(targetRunId).trim())) {
      rowNumber = i + 1;
      break;
    }
  }

  if (rowNumber === -1) {
    throw new Error(targetRunId ? `No GENERATED item found for ${targetRunId}.` : 'No GENERATED item found.');
  }

  const item = rows[rowNumber - 1];
  const problemCode = String(item[3]).split(' ')[0].trim();
  const codeUrl = item[10];

  // Submit se pehle status save karte hain.
  resultsSheet.getRange(rowNumber, 10).setValue('SUBMITTING');
  SpreadsheetApp.flush();

  try {
    const codeFileId = getFileIdFromUrl(codeUrl);
    const code = DriveApp.getFileById(codeFileId)
      .getBlob()
      .getDataAsString();

    const domjudgeProblemId = getBenchmarkSubmissionProblemId_(ss, problemCode);
    const submissionId = submitToDomjudge(code, domjudgeProblemId);

    if (!submissionId) {
      throw new Error('DOMjudge submission failed; see event-log for the response.');
    }

    resultsSheet.getRange(rowNumber, 12).setValue(String(submissionId));
    resultsSheet.getRange(rowNumber, 10).setValue('JUDGE_SUBMITTED');
    resultsSheet.getRange(rowNumber, 18).setValue('');

    return `${problemCode} submitted: ${submissionId}`;

  } catch (error) {
    resultsSheet.getRange(rowNumber, 10).setValue('SUBMISSION_ERROR');
    resultsSheet.getRange(rowNumber, 18)
      .setValue(String(error.message || error));

    throw error;
  }
}

/**
 * Fetches the DOMjudge verdict for the first submitted benchmark item.
 * It deliberately uses the central polling helper, so benchmark and normal
 * flowchart evaluation call DOMjudge in the same way.
 */
function pollOneBenchmarkVerdict(targetRunId) {
  return withManualBenchmarkAction_(targetRunId, () => pollOneBenchmarkVerdict_(targetRunId));
}

function pollOneBenchmarkVerdict_(targetRunId, targetRow) {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  const rows = resultsSheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    const item = rows[i];
    if (String(item[9]).trim() !== 'JUDGE_SUBMITTED') continue;
    if (targetRunId && String(item[0]).trim() !== String(targetRunId).trim()) continue;
    if (targetRow && i + 1 !== targetRow) continue;

    const rowNumber = i + 1;
    const problemCode = String(item[3]).split(' ')[0].trim();
    const submissionId = String(item[11] || '').trim();
    if (!submissionId) {
      throw new Error(`${problemCode} is JUDGE_SUBMITTED but has no DOMjudge submission ID.`);
    }

    const domjudgeProblemId = getBenchmarkSubmissionProblemId_(ss, problemCode);
    const verdict = pollJudgement(submissionId, domjudgeProblemId);
    if (!verdict) {
      return `${problemCode} (${submissionId}) is still waiting for a verdict.`;
    }

    resultsSheet.getRange(rowNumber, 13).setValue(verdict); // New Verdict
    resultsSheet.getRange(rowNumber, 10).setValue('VERDICT_READY');
    resultsSheet.getRange(rowNumber, 18).setValue('');
    refreshBenchmarkRunStatus_(ss, String(item[0]));
    return `${problemCode} (${submissionId}) verdict: ${verdict}`;
  }

  throw new Error(targetRunId ? `No JUDGE_SUBMITTED benchmark item found for ${targetRunId}.` : 'No JUDGE_SUBMITTED benchmark item found.');
}

/** Prompts for the parent run so actions cannot accidentally affect another run. */
function promptBenchmarkRunId_(action) {
  const ui = SpreadsheetApp.getUi();
  const prompt = ui.prompt('Benchmark Runner', `Enter the Run ID to ${action}, for example RUN-002:`, ui.ButtonSet.OK_CANCEL);
  if (prompt.getSelectedButton() !== ui.Button.OK) return '';
  const runId = String(prompt.getResponseText() || '').trim();
  if (!/^RUN-\d+$/.test(runId)) throw new Error('Enter a valid Run ID, for example RUN-002.');
  return runId;
}

function generateNextBenchmarkItemForRun() {
  const runId = promptBenchmarkRunId_('generate the next item');
  return runId ? generateOneBenchmarkItem(runId) : '';
}

function submitNextBenchmarkItemForRun() {
  const runId = promptBenchmarkRunId_('submit the next generated item');
  return runId ? submitOneBenchmarkItem(runId) : '';
}

function pollNextBenchmarkVerdictForRun() {
  const runId = promptBenchmarkRunId_('poll the next verdict');
  return runId ? pollOneBenchmarkVerdict(runId) : '';
}

const BENCHMARK_RUN_SUMMARY_HEADERS = [
  'Run ID', 'Set Name', 'Model', 'Reasoning Level', 'Run Status',
  'Total Items', 'Queued', 'Generated', 'Judge Submitted', 'Verdict Ready',
  'AC', 'WA', 'Other Verdicts', 'Errors', 'Input Tokens', 'Output Tokens',
  'Total Tokens', 'Total Response Time (ms)', 'Total Estimated Cost (USD)',
  'Last Updated At'
];

const BENCHMARK_DASHBOARD_HEADERS = [
  'Run ID', 'Set Name', 'Model', 'Reasoning Level', 'Status', 'Total Items',
  'AC', 'WA', 'Other Verdicts', 'Errors', 'Success Rate', 'Total Tokens',
  'Response Time (ms)', 'Estimated Cost (USD)', 'Last Updated At'
];

const BENCHMARK_NOTIFICATION_HEADERS = [
  'Run ID', 'Notification Type', 'Run Status', 'Message', 'Recorded At'
];

/** Returns a plain summary object. It can be tested without Apps Script services. */
function calculateBenchmarkRunSummary_(runRow, resultRows) {
  const summary = {
    runId: String(runRow[0] || '').trim(), setName: runRow[1] || '', model: runRow[2] || '',
    reasoningLevel: runRow[3] || '', total: 0, queued: 0, generated: 0,
    submitted: 0, ready: 0, ac: 0, wa: 0, otherVerdicts: 0, errors: 0,
    inputTokens: 0, outputTokens: 0, totalTokens: 0, responseTime: 0, cost: 0
  };
  resultRows.forEach(row => {
    if (String(row[0] || '').trim() !== summary.runId) return;
    summary.total += 1;
    const state = String(row[9] || '').trim();
    const verdict = String(row[12] || '').trim().toUpperCase();
    if (state === 'QUEUED') summary.queued += 1;
    if (state === 'GENERATED') summary.generated += 1;
    if (state === 'JUDGE_SUBMITTED') summary.submitted += 1;
    if (state === 'VERDICT_READY') summary.ready += 1;
    if (/ERROR$/.test(state) || state === 'ERROR') summary.errors += 1;
    if (verdict === 'AC' || verdict === 'ACCEPTED' || verdict === 'CORRECT') summary.ac += 1;
    else if (verdict === 'WA' || verdict === 'WRONG_ANSWER' || verdict === 'WRONG ANSWER') summary.wa += 1;
    else if (verdict) summary.otherVerdicts += 1;
    summary.inputTokens += Number(row[13]) || 0;
    summary.outputTokens += Number(row[14]) || 0;
    summary.totalTokens += Number(row[15]) || 0;
    summary.responseTime += Number(row[16]) || 0;
    summary.cost += Number(row[18]) || 0;
  });
  return summary;
}

function benchmarkRunStatusFromSummary_(summary) {
  if (!summary.total) return 'NEW';
  if (summary.ready + summary.errors === summary.total) return summary.errors ? 'COMPLETED_WITH_ERRORS' : 'COMPLETED';
  if (summary.errors && !summary.queued && !summary.generated && !summary.submitted) return 'FAILED';
  if (summary.queued) return 'QUEUED';
  return 'RUNNING';
}

/** Produces summary-sheet rows without using Apps Script services. */
function buildBenchmarkRunSummaryRows_(runs, resultRows, now) {
  return runs.map(run => {
    const summary = calculateBenchmarkRunSummary_(run, resultRows);
    const status = benchmarkRunStatusFromSummary_(summary);
    return [summary.runId, summary.setName, summary.model, summary.reasoningLevel, status,
      summary.total, summary.queued, summary.generated, summary.submitted, summary.ready,
      summary.ac, summary.wa, summary.otherVerdicts, summary.errors, summary.inputTokens,
      summary.outputTokens, summary.totalTokens, summary.responseTime,
      Number(summary.cost.toFixed(9)), now];
  });
}

/** Converts run summary rows into dashboard metrics and rows. */
function buildBenchmarkDashboardData_(summaryRows) {
  const metrics = {totalRuns: summaryRows.length, completed: 0, completedWithErrors: 0,
    active: 0, ac: 0, wa: 0, cost: 0};
  const rows = summaryRows.map(row => {
    const status = String(row[4] || '');
    if (status === 'COMPLETED') metrics.completed += 1;
    else if (status === 'COMPLETED_WITH_ERRORS' || status === 'FAILED') metrics.completedWithErrors += 1;
    else metrics.active += 1;
    metrics.ac += Number(row[10]) || 0;
    metrics.wa += Number(row[11]) || 0;
    metrics.cost += Number(row[18]) || 0;
    const total = Number(row[5]) || 0;
    const successRate = total ? (Number(row[10]) || 0) / total : 0;
    return [row[0], row[1], row[2], row[3], status, total, row[10], row[11], row[12], row[13],
      successRate, row[16], row[17], row[18], row[19]];
  });
  metrics.cost = Number(metrics.cost.toFixed(9));
  return {metrics, rows};
}

function ensureBenchmarkRunSummarySheet_(ss) {
  let sheet = ss.getSheetByName('BenchmarkRunSummary');
  if (!sheet) {
    sheet = ss.insertSheet('BenchmarkRunSummary');
    sheet.getRange(1, 1, 1, BENCHMARK_RUN_SUMMARY_HEADERS.length).setValues([BENCHMARK_RUN_SUMMARY_HEADERS]);
    sheet.setFrozenRows(1);
  }
  const headers = sheet.getRange(1, 1, 1, BENCHMARK_RUN_SUMMARY_HEADERS.length).getValues()[0];
  if (JSON.stringify(headers) !== JSON.stringify(BENCHMARK_RUN_SUMMARY_HEADERS)) {
    throw new Error('BenchmarkRunSummary has unexpected headers; it was not changed.');
  }
  return sheet;
}

/** Rebuilds the summary sheet from BenchmarkRuns and BenchmarkResults. */
function refreshBenchmarkRunSummary() {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const runsSheet = ss.getSheetByName('BenchmarkRuns');
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  if (!runsSheet || !resultsSheet) throw new Error('BenchmarkRuns or BenchmarkResults tab not found.');
  const runs = runsSheet.getDataRange().getValues().slice(1);
  const resultRows = resultsSheet.getDataRange().getValues().slice(1);
  const summarySheet = ensureBenchmarkRunSummarySheet_(ss);
  if (summarySheet.getLastRow() > 1) {
    summarySheet.getRange(2, 1, summarySheet.getLastRow() - 1, BENCHMARK_RUN_SUMMARY_HEADERS.length).clearContent();
  }
  const output = buildBenchmarkRunSummaryRows_(runs, resultRows, new Date());
  if (output.length) summarySheet.getRange(2, 1, output.length, BENCHMARK_RUN_SUMMARY_HEADERS.length).setValues(output);
  return `${output.length} benchmark run summaries refreshed.`;
}

function ensureBenchmarkDashboardSheet_(ss) {
  let sheet = ss.getSheetByName('BenchmarkDashboard');
  if (!sheet) sheet = ss.insertSheet('BenchmarkDashboard');
  const headers = sheet.getRange(7, 1, 1, BENCHMARK_DASHBOARD_HEADERS.length).getValues()[0];
  if (headers.some(Boolean) && JSON.stringify(headers) !== JSON.stringify(BENCHMARK_DASHBOARD_HEADERS)) {
    throw new Error('BenchmarkDashboard has unexpected headers; it was not changed.');
  }
  return sheet;
}

/** Rebuilds a readable overview of all benchmark runs. */
function refreshBenchmarkDashboard() {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const runsSheet = ss.getSheetByName('BenchmarkRuns');
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  if (!runsSheet || !resultsSheet) throw new Error('BenchmarkRuns or BenchmarkResults tab not found.');
  const summaries = buildBenchmarkRunSummaryRows_(runsSheet.getDataRange().getValues().slice(1),
    resultsSheet.getDataRange().getValues().slice(1), new Date());
  const dashboard = ensureBenchmarkDashboardSheet_(ss);
  const data = buildBenchmarkDashboardData_(summaries);
  dashboard.getRange(1, 1).setValue('Benchmark Dashboard');
  dashboard.getRange(3, 1, 1, 7).setValues([['Total Runs', 'Completed', 'Completed with Errors', 'Active', 'Total AC', 'Total WA', 'Total Cost (USD)']]);
  dashboard.getRange(4, 1, 1, 7).setValues([[data.metrics.totalRuns, data.metrics.completed,
    data.metrics.completedWithErrors, data.metrics.active, data.metrics.ac, data.metrics.wa, data.metrics.cost]]);
  dashboard.getRange(7, 1, 1, BENCHMARK_DASHBOARD_HEADERS.length).setValues([BENCHMARK_DASHBOARD_HEADERS]);
  if (dashboard.getLastRow() > 7) {
    dashboard.getRange(8, 1, dashboard.getLastRow() - 7, BENCHMARK_DASHBOARD_HEADERS.length).clearContent();
  }
  if (data.rows.length) dashboard.getRange(8, 1, data.rows.length, BENCHMARK_DASHBOARD_HEADERS.length).setValues(data.rows);
  dashboard.setFrozenRows(7);
  return `Dashboard refreshed for ${data.metrics.totalRuns} benchmark runs.`;
}

function ensureBenchmarkNotificationSheet_(ss) {
  let sheet = ss.getSheetByName('BenchmarkNotifications');
  if (!sheet) {
    sheet = ss.insertSheet('BenchmarkNotifications');
    sheet.getRange(1, 1, 1, BENCHMARK_NOTIFICATION_HEADERS.length).setValues([BENCHMARK_NOTIFICATION_HEADERS]);
    sheet.setFrozenRows(1);
  }
  const headers = sheet.getRange(1, 1, 1, BENCHMARK_NOTIFICATION_HEADERS.length).getValues()[0];
  if (JSON.stringify(headers) !== JSON.stringify(BENCHMARK_NOTIFICATION_HEADERS)) {
    throw new Error('BenchmarkNotifications has unexpected headers; it was not changed.');
  }
  return sheet;
}

function recordBenchmarkCompletionNotification_(ss, summary, status) {
  const sheet = ensureBenchmarkNotificationSheet_(ss);
  const existing = sheet.getDataRange().getValues().slice(1).some(row =>
    String(row[0]).trim() === summary.runId && String(row[1]).trim() === 'RUN_COMPLETED' && String(row[2]).trim() === status);
  if (existing) return false;
  const message = `${summary.runId} ${status}: ${summary.ac} AC, ${summary.wa} WA, ${summary.errors} errors, $${summary.cost.toFixed(6)} estimated cost.`;
  sheet.appendRow([summary.runId, 'RUN_COMPLETED', status, message, new Date()]);
  return true;
}

/** Records one in-sheet completion notification per finished benchmark run. */
function recordBenchmarkCompletionNotifications() {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const runsSheet = ss.getSheetByName('BenchmarkRuns');
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  if (!runsSheet || !resultsSheet) throw new Error('BenchmarkRuns or BenchmarkResults tab not found.');
  const runs = runsSheet.getDataRange().getValues().slice(1);
  const resultRows = resultsSheet.getDataRange().getValues().slice(1);
  let created = 0;
  runs.forEach(run => {
    const summary = calculateBenchmarkRunSummary_(run, resultRows);
    const status = benchmarkRunStatusFromSummary_(summary);
    if (/^COMPLETED|^FAILED/.test(status) && recordBenchmarkCompletionNotification_(ss, summary, status)) created += 1;
  });
  return `${created} completion notification(s) recorded.`;
}

/** Keeps the parent run status and finished time consistent after a verdict/error. */
function refreshBenchmarkRunStatus_(ss, runId) {
  const runsSheet = ss.getSheetByName('BenchmarkRuns');
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  if (!runsSheet || !resultsSheet || !runId) return;
  const runs = runsSheet.getDataRange().getValues();
  const index = runs.findIndex((row, rowIndex) => rowIndex > 0 && String(row[0]) === String(runId));
  if (index < 1) return;
  const summary = calculateBenchmarkRunSummary_(runs[index], resultsSheet.getDataRange().getValues().slice(1));
  const status = benchmarkRunStatusFromSummary_(summary);
  runsSheet.getRange(index + 1, 5).setValue(status);
  if (/^COMPLETED|^FAILED/.test(status)) {
    runsSheet.getRange(index + 1, 7).setValue(new Date());
    recordBenchmarkCompletionNotification_(ss, summary, status);
  }
}

/** Validates a run's selected data and every FCP-to-DOMjudge mapping without submitting code. */
function validateBenchmarkRun(runId) {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();
  const targetRunId = String(runId || '').trim();
  if (!targetRunId) throw new Error('Run ID is required.');
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const runsSheet = ss.getSheetByName('BenchmarkRuns');
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  if (!runsSheet || !resultsSheet) throw new Error('BenchmarkRuns or BenchmarkResults tab not found.');
  const run = runsSheet.getDataRange().getValues().slice(1).find(row => String(row[0]).trim() === targetRunId);
  if (!run) throw new Error(`${targetRunId} was not found in BenchmarkRuns.`);
  const items = resultsSheet.getDataRange().getValues().slice(1).filter(row => String(row[0]).trim() === targetRunId);
  if (!items.length) throw new Error(`${targetRunId} has no queued result items. Queue the run before validation.`);
  const config = getConfiguredDomjudge_();
  const failures = [];
  items.forEach(item => {
    const problemCode = String(item[3] || '').split(' ')[0].trim();
    try {
      const problemId = getBenchmarkSubmissionProblemId_(ss, problemCode);
      getDomjudgeContestForProblem_(problemId, config);
    } catch (error) {
      failures.push(`${problemCode || 'blank problem'}: ${String(error.message || error)}`);
    }
  });
  if (failures.length) throw new Error(`${targetRunId} validation failed:\n${failures.join('\n')}`);
  return `${targetRunId} is valid: ${items.length} items have Meta and DOMjudge contest mappings.`;
}

function promptBenchmarkRunValidation() {
  const ui = SpreadsheetApp.getUi();
  const response = ui.prompt('Validate benchmark run', 'Enter a queued Run ID, for example RUN-009:', ui.ButtonSet.OK_CANCEL);
  if (response.getSelectedButton() !== ui.Button.OK) return;
  ui.alert(validateBenchmarkRun(response.getResponseText()));
}

/** Retries the first failed submission that already has generated code. */
function retryOneBenchmarkSubmission() {
  return withManualBenchmarkAction_(null, () => retryOneBenchmarkSubmission_());
}

function retryOneBenchmarkSubmission_() {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  const rows = resultsSheet.getDataRange().getValues();

  for (let i = 1; i < rows.length; i++) {
    const item = rows[i];
    if (String(item[9]).trim() !== 'SUBMISSION_ERROR' || !String(item[10]).trim()) continue;

    const rowNumber = i + 1;
    const problemCode = String(item[3]).split(' ')[0].trim();
    resultsSheet.getRange(rowNumber, 10).setValue('SUBMITTING');
  SpreadsheetApp.flush();
    try {
      const code = DriveApp.getFileById(getFileIdFromUrl(item[10])).getBlob().getDataAsString();
      const submissionId = submitToDomjudge(code, getBenchmarkSubmissionProblemId_(ss, problemCode));
      if (!submissionId) throw new Error('DOMjudge submission failed; see event-log for the response.');
      resultsSheet.getRange(rowNumber, 12).setValue(String(submissionId));
      resultsSheet.getRange(rowNumber, 10).setValue('JUDGE_SUBMITTED');
      resultsSheet.getRange(rowNumber, 18).setValue('');
      return `${problemCode} retried as submission ${submissionId}`;
    } catch (error) {
      resultsSheet.getRange(rowNumber, 10).setValue('SUBMISSION_ERROR');
      resultsSheet.getRange(rowNumber, 18).setValue(String(error.message || error));
      throw error;
    }
  }
  throw new Error('No retryable SUBMISSION_ERROR item with generated code found.');
}

/** Prompts for two run IDs, then creates a row-level comparison report. */
function promptBenchmarkRunComparison() {
  const ui = SpreadsheetApp.getUi();
  const first = ui.prompt('Benchmark comparison', 'Enter first Run ID, for example RUN-002:', ui.ButtonSet.OK_CANCEL);
  if (first.getSelectedButton() !== ui.Button.OK) return;
  const second = ui.prompt('Benchmark comparison', 'Enter second Run ID:', ui.ButtonSet.OK_CANCEL);
  if (second.getSelectedButton() !== ui.Button.OK) return;
  const message = buildBenchmarkRunComparisonReport(first.getResponseText(), second.getResponseText());
  ui.alert(message);
}

/** Builds a report with verdict changes for any two benchmark runs. */
function buildBenchmarkRunComparisonReport(runA, runB) {
  const SPREADSHEET_ID = getBenchmarkSpreadsheetId_();
  const firstRun = String(runA || '').trim();
  const secondRun = String(runB || '').trim();
  if (!firstRun || !secondRun || firstRun === secondRun) {
    throw new Error('Provide two different Run IDs.');
  }
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const runsSheet = ss.getSheetByName('BenchmarkRuns');
  const resultsSheet = ss.getSheetByName('BenchmarkResults');
  if (!runsSheet || !resultsSheet) throw new Error('BenchmarkRuns or BenchmarkResults tab not found.');
  const configuredRuns = runsSheet.getDataRange().getValues().slice(1);
  const runConfigA = configuredRuns.find(row => String(row[0]).trim() === firstRun);
  const runConfigB = configuredRuns.find(row => String(row[0]).trim() === secondRun);
  if (!runConfigA || !runConfigB) throw new Error('Both Run IDs must exist in BenchmarkRuns.');
  if (String(runConfigA[1]) !== String(runConfigB[1])) {
    throw new Error('Both runs must use the same benchmark set.');
  }
  const resultRows = resultsSheet.getDataRange().getValues();
  const byRun = {};
  const itemCounts = {};
  resultRows.slice(1).forEach(row => {
    const id = String(row[0]).trim();
    if (id !== firstRun && id !== secondRun) return;
    const key = `${row[2]}|${String(row[3]).split(' ')[0]}`;
    if (!byRun[id]) byRun[id] = {};
    itemCounts[`${id}::${key}`] = (itemCounts[`${id}::${key}`] || 0) + 1;
    byRun[id][key] = row;
  });
  if (!Object.keys(byRun[firstRun] || {}).length || !Object.keys(byRun[secondRun] || {}).length) {
    throw new Error('Both Run IDs must have rows in BenchmarkResults.');
  }

  const setsA = [...new Set(Object.values(byRun[firstRun]).map(row => String(row[1])))];
  const setsB = [...new Set(Object.values(byRun[secondRun]).map(row => String(row[1])))];
  if (setsA.length !== 1 || setsB.length !== 1 || setsA[0] !== setsB[0]) {
    throw new Error('Both runs must use the same benchmark set.');
  }
  const keys = [...new Set([...Object.keys(byRun[firstRun]), ...Object.keys(byRun[secondRun])])].sort();
  const duplicates = Object.keys(itemCounts)
    .filter(key => itemCounts[key] > 1)
    .map(key => key.replace('::', ': '));
  if (duplicates.length) throw new Error(`Duplicate benchmark items found; comparison was not created: ${duplicates.join(', ')}`);
  const rows = [[
    'Run A', 'Run B', 'Item Row', 'Problem ID', 'Verdict A', 'Verdict B', 'Comparison', 'Review Needed'
  ]];
  keys.forEach(key => {
    const a = byRun[firstRun][key] || [];
    const b = byRun[secondRun][key] || [];
    const verdictA = String(a[12] || 'PENDING');
    const verdictB = String(b[12] || 'PENDING');
    let comparison = 'PENDING';
    if (verdictA !== 'PENDING' && verdictB !== 'PENDING') {
      comparison = verdictA === verdictB ? 'SAME_VERDICT' : `${verdictA}→${verdictB}`;
    }
    const review = comparison === 'PENDING' ? 'Yes — verdict is not ready in both runs' : '';
    rows.push([firstRun, secondRun, a[2] || b[2] || '', a[3] || b[3] || '', verdictA, verdictB, comparison, review]);
  });

  const reportName = `BenchmarkComparison_${firstRun}_${secondRun}`.replace(/[^a-zA-Z0-9_-]/g, '_');
  if (ss.getSheetByName(reportName)) throw new Error('This comparison report already exists; existing report was not changed.');
  const report = ss.insertSheet(reportName);
  report.getRange(1, 1, rows.length, rows[0].length).setValues(rows);
  report.setFrozenRows(1);
  return `${reportName} created for ${firstRun} and ${secondRun}.`;
}
