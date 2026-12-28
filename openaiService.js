/** OpenAI adapter. Secrets remain in Script Properties. */
function getOpenAIApiKey() {
  return PropertiesService.getScriptProperties().getProperty(getConfig().openaiApiKeyProperty);
}

/** Explicit model capabilities; unsupported settings fail rather than being ignored. */
function getOpenAIReasoningLevels_(model) {
  const raw = PropertiesService.getScriptProperties().getProperty('OPENAI_MODEL_CAPABILITIES');
  if (raw) {
    let registry;
    try { registry = JSON.parse(raw); } catch (_) { throw new Error('OPENAI_MODEL_CAPABILITIES must be valid JSON.'); }
    if (Object.prototype.hasOwnProperty.call(registry, model)) {
      if (!Array.isArray(registry[model])) throw new Error('Model reasoning capabilities must be an array.');
      return registry[model];
    }
  }
  if (/^gpt-4(?:\.|o)/.test(model)) return [];
  if (/^(?:o[134](?:-|$)|gpt-[56](?:[.-]|$))/.test(model)) return ['low', 'medium', 'high'];
  return [];
}

function validateOpenAIReasoning_(model, effort) {
  const value = String(effort || 'default').trim().toLowerCase();
  if (value === 'default') return '';
  if (!getOpenAIReasoningLevels_(model).includes(value)) {
    throw new Error('Reasoning ' + value + ' is not configured as supported for ' + model + '. Choose default or configure verified model capabilities.');
  }
  return value;
}

function processOpenAIImageRequest(fileId, promptText, temperature, modelOverride, reasoningLevel) {
  const cfg = getConfig();
  const model = String(modelOverride || cfg.openaiModel || '').trim();
  if (!/^[A-Za-z0-9][A-Za-z0-9._:-]*$/.test(model)) throw new Error('A valid OpenAI model ID is required.');
  const effort = validateOpenAIReasoning_(model, reasoningLevel);
  const apiKey = getOpenAIApiKey();
  if (!apiKey) throw new Error('OPENAI_API_KEY is missing in Script Properties.');
  const blob = DriveApp.getFileById(fileId).getBlob();
  const mime = String(blob.getContentType()).toLowerCase();
  const bytes = blob.getBytes();
  if (!bytes.length || bytes.length > 20 * 1024 * 1024) throw new Error('Use a non-empty flowchart file smaller than 20 MB.');
  const data = 'data:' + mime + ';base64,' + Utilities.base64Encode(bytes);
  let attachment;
  if (mime === 'application/pdf') attachment = {type: 'input_file', filename: 'flowchart.pdf', file_data: data};
  else if (['image/png', 'image/jpeg', 'image/webp', 'image/gif'].includes(mime)) attachment = {type: 'input_image', image_url: data, detail: 'high'};
  else throw new Error('Unsupported flowchart format. Use PDF, PNG, JPEG, WEBP or a non-animated GIF.');
  const request = {model: model, store: false, input: [{role: 'user', content: [{type: 'input_text', text: promptText}, attachment]}]};
  if (effort) request.reasoning = {effort: effort};
  // Temperature is deliberately omitted: it is not supported by all models.
  const started = Date.now();
  let response;
  try {
    response = UrlFetchApp.fetch('https://api.openai.com/v1/responses', {method: 'post', contentType: 'application/json',
      headers: {Authorization: 'Bearer ' + apiKey}, payload: JSON.stringify(request), muteHttpExceptions: true});
  } catch (_) { throw new Error('OpenAI network request failed. Review the result before retrying.'); }
  const status = response.getResponseCode();
  if (status < 200 || status >= 300) throw new Error(typeof evaluationProviderHttpError_==='function'?evaluationProviderHttpError_('openai',status,response.getContentText()):'OpenAI HTTP ' + status + '. Check account access, credit and selected model parameters.');
  let payload;
  try { payload = JSON.parse(response.getContentText()); } catch (_) { throw new Error('OpenAI returned invalid JSON.'); }
  const output = extractOpenAIOutputText_(payload);
  const code = cleanCodeBlock(output);
  if (!String(code || '').trim()) throw new Error('OpenAI returned empty code.');
  const metadata = extractOpenAIMetadata_(payload, Date.now() - started);
  metadata.inputFormat = mime;
  metadata.provider = 'openai'; metadata.requestedModel = model; metadata.reasoningLevel = effort || 'default';
  return {content: code, metadata: metadata};
}

function extractOpenAIOutputText_(payload) {
  if (payload.error || payload.status !== 'completed') throw new Error('OpenAI response is incomplete or failed; no code will be saved or submitted.');
  const messages = (payload.output || []).filter(item => item.type === 'message' && item.role === 'assistant');
  if (messages.some(item => item.status && item.status !== 'completed')) throw new Error('OpenAI returned an incomplete message.');
  const parts = [].concat.apply([], messages.map(item => item.content || []));
  if (parts.some(part => part.type === 'refusal')) throw new Error('OpenAI refused this request; no code will be submitted.');
  const text = parts.filter(part => part.type === 'output_text').map(part => part.text || '').join('\n');
  if (!text.trim()) throw new Error('OpenAI returned no generated code.');
  return text;
}

function extractOpenAIMetadata_(payload, elapsedMs) {
  const usage = payload.usage || {};
  const known = name => usage[name] == null ? '' : Number(usage[name]);
  const input = known('input_tokens'), output = known('output_tokens');
  const thoughts = Number((usage.output_tokens_details || {}).reasoning_tokens || 0);
  return {inputTokens: input, outputTokens: output, totalTokens: known('total_tokens'), responseTime: elapsedMs,
    thoughtsTokenCount: thoughts, textTokenCount: output === '' ? '' : Math.max(0, output - thoughts), imageTokenCount: '',
    billableOutputTokens: output, cachedInputTokens: Number((usage.input_tokens_details || {}).cached_tokens || 0),
    safetyRatings: '', finishReason: payload.status, citationMetadata: '', modelVersion: payload.model || '', responseId: payload.id || ''};
}
