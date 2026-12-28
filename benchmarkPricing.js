/** Versioned, auditable estimates. Missing price or usage is unknown, not zero. */
function benchmarkPricingRecord_(ss, model, usage, asOf) {
  const sheet = ss.getSheetByName('ModelPricing');
  if (!sheet) return {cost: '', reason: 'No ModelPricing tab.'};
  const values = sheet.getDataRange().getValues();
  const headers = (values[0] || []).map(h => String(h).trim());
  const index = name => headers.indexOf(name);
  const date = asOf ? new Date(asOf) : new Date();
  const effectiveIndex = index('Effective Date') >= 0 ? index('Effective Date') : 3;
  const sourceIndex = index('Source URL') >= 0 ? index('Source URL') : 4;
  const approvedIndex = index('Approved');
  const tierIndex = index('Pricing Tier');
  const requestedTier = typeof PropertiesService === 'undefined' ? 'standard' : (PropertiesService.getScriptProperties().getProperty('BENCHMARK_PRICING_TIER') || 'standard');
  const candidates = values.slice(1).filter(row => {
    if (String(row[0] || '').trim() !== String(model).trim()) return false;
    if (approvedIndex >= 0 && !/^(true|yes|approved)$/i.test(String(row[approvedIndex]))) return false;
    if (tierIndex >= 0 && String(row[tierIndex] || 'standard') !== requestedTier) return false;
    const effective = new Date(row[effectiveIndex]);
    return Number.isFinite(effective.getTime()) && effective <= date;
  }).sort((a,b) => new Date(b[effectiveIndex]) - new Date(a[effectiveIndex]));
  const row = candidates[0];
  if (!row) return {cost: '', reason: 'No approved effective price for this model and tier.'};
  const valid = v => v !== '' && v != null && Number.isFinite(Number(v)) && Number(v) >= 0;
  if (!valid(row[1]) || !valid(row[2]) || !/^https:\/\//.test(String(row[sourceIndex] || ''))) return {cost: '', reason: 'Rate or source URL is missing or invalid.'};
  const input = usage.promptTokenCount;
  let output = usage.billableOutputTokenCount;
  if (output == null) output = /^(gpt-|o\d)/i.test(String(model))
    ? usage.candidatesTokenCount
    : (valid(usage.candidatesTokenCount) ? Number(usage.candidatesTokenCount) + Number(usage.thoughtsTokenCount || 0) : '');
  if (!valid(input) || !valid(output)) return {cost: '', reason: 'Token usage is unknown.'};
  const cacheIndex = index('Cached Input USD per 1M');
  const cached = Math.min(Number(input), Math.max(0, Number(usage.cachedInputTokens || 0)));
  const cachedRate = cacheIndex >= 0 && valid(row[cacheIndex]) ? Number(row[cacheIndex]) : Number(row[1]);
  const versionIndex = index('Version');
  const snapshot = {model: model, tier: requestedTier, version: versionIndex >= 0 ? String(row[versionIndex] || '') : String(row[effectiveIndex]),
    effectiveDate: String(row[effectiveIndex]), source: String(row[sourceIndex]), inputUSDPerMillion: Number(row[1]),
    outputUSDPerMillion: Number(row[2]), cachedInputUSDPerMillion: cachedRate, inputTokens: Number(input), billableOutputTokens: Number(output), cachedInputTokens: cached};
  return {cost: Number((((Number(input)-cached)*Number(row[1]) + cached*cachedRate + Number(output)*Number(row[2]))/1000000).toFixed(9)), snapshot: snapshot};
}

function saveBenchmarkPricingEvidence_(ss, sheet, rowNumber, model, usage) {
  const record = benchmarkPricingRecord_(ss, model, usage);
  const column = ensureEvaluationMetadataColumn_(sheet, 'Pricing Snapshot');
  sheet.getRange(rowNumber, column).setValue(record.snapshot ? JSON.stringify(record.snapshot) : record.reason);
  return record.cost;
}
