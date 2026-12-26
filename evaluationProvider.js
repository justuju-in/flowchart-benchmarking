/** Provider-neutral boundary shared by Form processing and Benchmark Runner. */
function getEvaluationSettings_() {
  const cfg = getConfig();
  const props = PropertiesService.getScriptProperties();
  return {provider: cfg.evaluationProvider || 'gemini', model: cfg.evaluationProvider === 'openai' ? cfg.openaiModel : cfg.geminiModel,
    reasoning: String(props.getProperty('EVALUATION_REASONING_LEVEL') || 'default').trim()};
}

function processEvaluationRequest_(fileId, prompt, settings) {
  const provider = String(settings.provider || '').trim().toLowerCase();
  if (provider === 'openai') return processOpenAIImageRequest(fileId, prompt, undefined, settings.model, settings.reasoning);
  if (provider !== 'gemini') throw new Error('Choose Gemini or OpenAI.');
  const model = String(settings.model || '');
  if (!/^[A-Za-z0-9][A-Za-z0-9._:-]*$/.test(model)) throw new Error('A valid Gemini model ID is required.');
  const key = getGeminiApiKey();
  if (!key) throw new Error('GEMINI_API_KEY is missing in Script Properties.');
  const blob = DriveApp.getFileById(fileId).getBlob();
  const mime = blob.getContentType();
  if (!['application/pdf', 'image/png', 'image/jpeg', 'image/webp', 'image/gif'].includes(mime)) throw new Error('Unsupported flowchart format.');
  const generation = {temperature: 0};
  if (settings.reasoning && settings.reasoning !== 'default') {
    if (!['low', 'medium', 'high'].includes(settings.reasoning)) throw new Error('Invalid Gemini reasoning level.');
    generation.thinkingConfig = {thinkingLevel: settings.reasoning};
  }
  const started = Date.now();
  let response;
  try {
    response = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent',
      {method: 'post', contentType: 'application/json', headers: {'x-goog-api-key': key}, muteHttpExceptions: true,
       payload: JSON.stringify({contents: [{parts: [{inline_data: {mime_type: mime, data: Utilities.base64Encode(blob.getBytes())}}, {text: prompt}]}], generationConfig: generation})});
  } catch (_) { throw new Error('Gemini network request failed.'); }
  if (response.getResponseCode() !== 200) throw new Error(typeof evaluationProviderHttpError_==='function'?evaluationProviderHttpError_('gemini',response.getResponseCode(),response.getContentText()):'Gemini HTTP ' + response.getResponseCode() + '. Check account access, credit and model parameters.');
  let json;
  try { json = JSON.parse(response.getContentText()); } catch (_) { throw new Error('Gemini returned invalid JSON.'); }
  const candidate = (json.candidates || [])[0];
  if (!candidate || candidate.finishReason !== 'STOP') throw new Error('Gemini response is blocked or incomplete; no code will be submitted.');
  const text = ((candidate.content || {}).parts || []).filter(part => !part.thought && typeof part.text === 'string').map(part => part.text).join('\n');
  const code = cleanCodeBlock(text);
  if (!String(code || '').trim()) throw new Error('Gemini returned empty code.');
  const usage = json.usageMetadata || {};
  return {content: code, metadata: {inputFormat:mime, provider: 'gemini', requestedModel: model, reasoningLevel: settings.reasoning || 'default',
    inputTokens: usage.promptTokenCount == null ? '' : usage.promptTokenCount,
    outputTokens: usage.candidatesTokenCount == null ? '' : usage.candidatesTokenCount,
    totalTokens: usage.totalTokenCount == null ? '' : usage.totalTokenCount,
    billableOutputTokens: usage.candidatesTokenCount == null ? '' : Number(usage.candidatesTokenCount) + Number(usage.thoughtsTokenCount || 0),
    thoughtsTokenCount: usage.thoughtsTokenCount || 0, responseTime: Date.now() - started,
    textTokenCount: usage.candidatesTokenCount || '', imageTokenCount: '', finishReason: candidate.finishReason,
    safetyRatings: JSON.stringify(candidate.safetyRatings || []), citationMetadata: JSON.stringify(candidate.citationMetadata || {}),
    modelVersion: json.modelVersion || model, responseId: json.responseId || ''}};
}

function ensureEvaluationMetadataColumn_(sheet, name) {
  const headers = sheet.getDataRange().getValues()[0] || [];
  const index = headers.indexOf(name);
  if (index >= 0) return index + 1;
  const column = headers.length + 1;
  if (sheet.getMaxColumns && column > sheet.getMaxColumns()) sheet.insertColumnsAfter(sheet.getMaxColumns(), column - sheet.getMaxColumns());
  sheet.getRange(1, column).setValue(name);
  return column;
}

function processEvaluationRow_(sheet, data, rowIndex, fileId, prompt) {
  const settings = getEvaluationSettings_();
  const saved = name => {const i = data[0].indexOf(name); return i < 0 ? '' : String(data[rowIndex][i] || '').trim();};
  settings.provider = saved('Requested Provider') || settings.provider;
  settings.model = saved('Requested Model') || (settings.provider === 'openai' ? getConfig().openaiModel : getConfig().geminiModel);
  settings.reasoning = saved('Requested Reasoning') || settings.reasoning;
  [['Requested Provider', settings.provider], ['Requested Model', settings.model], ['Requested Reasoning', settings.reasoning]].forEach(pair => {
    sheet.getRange(rowIndex + 1, ensureEvaluationMetadataColumn_(sheet, pair[0])).setValue(pair[1]);
  });
  return processEvaluationRequest_(fileId, prompt, settings);
}
