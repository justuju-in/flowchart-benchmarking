/**
 * OpenAI image generation adapter for the evaluation pipeline.
 *
 * Configure these Apps Script Script Properties:
 *   EVALUATION_PROVIDER = openai
 *   OPENAI_API_KEY = <secret>
 *   OPENAI_MODEL = gpt-4.1   (optional override)
 */

function getOpenAIApiKey() {
  return PropertiesService.getScriptProperties().getProperty(getConfig().openaiApiKeyProperty);
}

function processOpenAIImageRequest(fileId, promptText, temperature, modelOverride) {
  var cfg = getConfig();
  var apiKey = getOpenAIApiKey();
  if (!apiKey) throw new Error("Missing OPENAI_API_KEY in Script Properties.");

  var startedAt = new Date().getTime();
  try {
    var blob = DriveApp.getFileById(fileId).getBlob();
    var imageDataUrl = "data:" + blob.getContentType() + ";base64," +
      Utilities.base64Encode(blob.getBytes());
    var requestBody = {
      model: modelOverride || cfg.openaiModel,
      input: [{
        role: "user",
        content: [
          {type: "input_text", text: promptText},
          {type: "input_image", image_url: imageDataUrl, detail: "high"}
        ]
      }]
    };
    if (typeof temperature === "number") requestBody.temperature = temperature;

    var response = UrlFetchApp.fetch(cfg.openaiEndpoint, {
      method: "post",
      contentType: "application/json",
      headers: {Authorization: "Bearer " + apiKey},
      payload: JSON.stringify(requestBody),
      muteHttpExceptions: true
    });
    var status = response.getResponseCode();
    var responseText = response.getContentText();
    if (status < 200 || status >= 300) {
      // Do not write a raw response to logs: it may include sensitive request context.
      logEvent("OpenAI API error: HTTP " + status, cfg.logLevelError);
      return null;
    }

    var payload = JSON.parse(responseText);
    var output = extractOpenAIOutputText_(payload);
    if (!output) {
      logEvent("No text content in OpenAI response", cfg.logLevelError);
      return null;
    }
    return {
      content: cleanCodeBlock(output),
      metadata: extractOpenAIMetadata_(payload, new Date().getTime() - startedAt)
    };
  } catch (error) {
    logEvent("Error in processOpenAIImageRequest: " + error.toString(), cfg.logLevelError);
    return null;
  }
}

function extractOpenAIOutputText_(payload) {
  if (typeof payload.output_text === "string" && payload.output_text) return payload.output_text;
  var chunks = [];
  (payload.output || []).forEach(function(item) {
    (item.content || []).forEach(function(part) {
      if (part.type === "output_text" && typeof part.text === "string") chunks.push(part.text);
    });
  });
  return chunks.join("\n");
}

function extractOpenAIMetadata_(payload, elapsedMs) {
  var usage = payload.usage || {};
  var input = Number(usage.input_tokens || 0);
  var output = Number(usage.output_tokens || 0);
  return {
    inputTokens: input,
    outputTokens: output,
    totalTokens: Number(usage.total_tokens || input + output),
    responseTime: elapsedMs,
    thoughtsTokenCount: Number((usage.output_tokens_details || {}).reasoning_tokens || 0),
    textTokenCount: input,
    imageTokenCount: 0,
    safetyRatings: "[]",
    finishReason: payload.status || getConfig().defaultFinishReason,
    citationMetadata: "{}",
    modelVersion: payload.model || getConfig().openaiModel,
    responseId: payload.id || ""
  };
}
