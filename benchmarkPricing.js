// Date-only cells are calendar days in the workbook's timezone. Reject rollover
// dates (e.g. February 30) instead of letting JavaScript move them into March.
function benchmarkPriceDay_(value, zone) {
  if (typeof value === 'string') {
    const day = value.trim();
    if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) return '';
    const parsed = new Date(day + 'T00:00:00Z');
    return Number.isFinite(parsed.getTime()) && parsed.toISOString().slice(0,10) === day ? day : '';
  }
  if (!value || typeof value.getTime !== 'function' || !Number.isFinite(value.getTime())) return '';
  return zone && typeof Utilities !== 'undefined' && Utilities.formatDate
    ? Utilities.formatDate(value, zone, 'yyyy-MM-dd') : value.toISOString().slice(0,10);
}

/** Versioned, auditable estimates. Missing price or usage is unknown, not zero. */
function benchmarkPricingRecord_(ss, model, usage, asOf) {
  const sheet = ss.getSheetByName('ModelPricing');
  if (!sheet) return {cost: '', reason: 'No ModelPricing tab.'};
  const values = sheet.getDataRange().getValues();
  const headers = (values[0] || []).map(h => String(h).trim());
  const index = name => headers.indexOf(name);
  const zone = ss.getSpreadsheetTimeZone ? ss.getSpreadsheetTimeZone() : '';
  const date = benchmarkPriceDay_(asOf ?? new Date(), zone);
  if (!date) return {cost:'', reason:'Invalid pricing date.'};
  const expiryIndex = headers.findIndex(h => /^(Expiry Date|Expiration Date|Effective To|Valid Until)$/i.test(h));
  const minIndex = headers.findIndex(h => /^(Min|Minimum) (Input|Context|Input Context) Tokens$/i.test(h));
  const maxIndex = headers.findIndex(h => /^(Max|Maximum) (Input|Context|Input Context) Tokens$/i.test(h));
  const blank = v => v == null || (typeof v === 'string' && !v.trim());
  const limit = (v, fallback) => blank(v) ? fallback :
    (/^\d+$/.test(String(v).trim()) && Number.isSafeInteger(Number(v)) ? Number(v) : NaN);
  const input = limit(usage?.promptTokenCount, NaN);
  if (!Number.isFinite(input)) return {cost:'', reason:'Input token usage is unknown.'};
  const effectiveIndex = index('Effective Date') >= 0 ? index('Effective Date') : 3;
  const sourceIndex = index('Source URL') >= 0 ? index('Source URL') : 4;
  const approvedIndex = index('Approved');
  const tierIndex = index('Pricing Tier');
  const requestedTier = typeof PropertiesService === 'undefined' ? 'standard' : (PropertiesService.getScriptProperties().getProperty('BENCHMARK_PRICING_TIER') || 'standard');
  const candidates = [];
  for (const row of values.slice(1)) {
    if (String(row[0] || '').trim() !== String(model).trim()) continue;
    if (approvedIndex >= 0 && !/^(true|yes|approved)$/i.test(String(row[approvedIndex]))) continue;
    if (tierIndex >= 0 && String(row[tierIndex] || 'standard') !== requestedTier) continue;
    const start = benchmarkPriceDay_(row[effectiveIndex], zone);
    const end = blank(row[expiryIndex]) ? null : benchmarkPriceDay_(row[expiryIndex], zone);
    const min = limit(row[minIndex], 0);
    const max = limit(row[maxIndex], Infinity);
    if (!start || end === '' || (end && end < start) || !(min <= max)) continue;
    if (date < start || (end && date > end) || input < min || input > max) continue;
    candidates.push({row, start, end, min, max});
  }
  candidates.sort((a,b) => b.start.localeCompare(a.start));
  if (!candidates.length) return {cost:'', reason:'No applicable price for this model, tier, date and input size.'};
  const {row, start, end, min, max} = candidates[0];
  if (candidates[1]?.start === start) return {cost:'', reason:'Ambiguous pricing: multiple applicable rates.'};
  const valid = v => v !== '' && v != null && Number.isFinite(Number(v)) && Number(v) >= 0;
  if (!valid(row[1]) || !valid(row[2]) || !/^https:\/\//.test(String(row[sourceIndex] || ''))) return {cost: '', reason: 'Rate or source URL is missing or invalid.'};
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
    effectiveDate: start, expiryDate: end, minInputTokens: min, maxInputTokens: Number.isFinite(max) ? max : null, source: String(row[sourceIndex]), inputUSDPerMillion: Number(row[1]),
    outputUSDPerMillion: Number(row[2]), cachedInputUSDPerMillion: cachedRate, inputTokens: Number(input), billableOutputTokens: Number(output), cachedInputTokens: cached};
  return {cost: Number((((Number(input)-cached)*Number(row[1]) + cached*cachedRate + Number(output)*Number(row[2]))/1000000).toFixed(9)), snapshot: snapshot};
}

function saveBenchmarkPricingEvidence_(ss, sheet, rowNumber, model, usage) {
  const record = benchmarkPricingRecord_(ss, model, usage);
  const column = ensureEvaluationMetadataColumn_(sheet, 'Pricing Snapshot');
  sheet.getRange(rowNumber, column).setValue(record.snapshot ? JSON.stringify(record.snapshot) : record.reason);
  return record.cost;
}
