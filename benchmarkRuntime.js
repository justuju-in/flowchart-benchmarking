/** Read-only runtime identity for deployment verification. No secrets are returned. */
function benchmarkRuntimeInfo() {
  const cfg=getConfig();
  const props=PropertiesService.getScriptProperties();
  return {scriptId:ScriptApp.getScriptId(),spreadsheetId:getBenchmarkSpreadsheetId_(),
    provider:cfg.evaluationProvider,geminiModel:cfg.geminiModel,openaiModel:cfg.openaiModel,
    hasGeminiKey:Boolean(props.getProperty(cfg.geminiApiKeyProperty)),hasOpenAIKey:Boolean(props.getProperty(cfg.openaiApiKeyProperty)),
    features:{csv:typeof downloadBenchmarkReportCsv==='function',review:typeof addBenchmarkReviewFields==='function',
      pdfInput:typeof processOpenAIImageRequest==='function',comparisonReceipts:typeof buildBenchmarkComparison_==='function',
      safeRetry:typeof retryBenchmarkItem==='function',perItemPolling:true}};
}
