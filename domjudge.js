/**
 * domjudge.js - DOMjudge API specific utilities
 * 
 * This file contains specialized utilities for interacting with the DOMjudge API.
 * These functions build on the generic API utilities from apiUtils.js.
 */

/**
 * Creates a DOMjudge submission URL from contest ID.
 * 
 * @param {string} baseUrl - The base DOMjudge API URL
 * @param {string} contestId - The contest ID
 * @returns {string} The full submissions URL
 */
function createDomjudgeSubmissionUrl(baseUrl, contestId) {
  return `${baseUrl}/contests/${contestId}/submissions`;
}

/**
 * Creates a DOMjudge judgements URL with optional submission ID filter.
 * 
 * @param {string} baseUrl - The base DOMjudge API URL
 * @param {string} contestId - The contest ID
 * @param {string} [submissionId] - Optional submission ID to filter judgements
 * @returns {string} The full judgements URL
 */
function createDomjudgeJudgementsUrl(baseUrl, contestId, submissionId) {
  let url = `${baseUrl}/contests/${contestId}/judgements`;
  if (submissionId) {
    url += `?submission_id=${encodeURIComponent(submissionId)}&strict=false`;
  }
  return url;
}

/**
 * Creates authorization headers for DOMjudge API using student credentials.
 * 
 * @returns {Object} Headers with student authorization
 */
function createDomjudgeStudentAuthHeaders(config) {
  const username = config.domjudgeUser;
  const password = config.domjudgePass;
  return createBasicAuthHeaders(username, password);
}

/**
 * Creates authorization headers for DOMjudge API using admin credentials.
 * 
 * @returns {Object} Headers with admin authorization
 */
function createDomjudgeAdminAuthHeaders(config) {
  const username = config.domjudgeAdminUser;
  const password = config.domjudgeAdminPass;
  return createBasicAuthHeaders(username, password);
}

/** Ensures this copied script cannot call a judge until configured safely. */
function getConfiguredDomjudge_() {
  const config = getConfig();
  const missing = [
    ["DOMJUDGE_BASE_URL", config.domjudgeApiUrl],
    ["DOMJUDGE_USERNAME", config.domjudgeUser],
    ["DOMJUDGE_PASSWORD", config.domjudgePass]
  ].filter(function(entry) { return !entry[1]; })
    .map(function(entry) { return entry[0]; });

  if (missing.length) {
    throw new Error("Set copied-test Script Properties before using DOMjudge: " + missing.join(", "));
  }
  if (!getDomjudgeContestIds_(config).length) {
    throw new Error("Set DOMJUDGE_CONTEST_IDS (or the legacy DOMJUDGE_CONTEST_ID) in copied-test Script Properties.");
  }
  return config;
}

/**
 * Returns the configured contest IDs. DOMJUDGE_CONTEST_ID remains supported
 * for a one-contest setup; DOMJUDGE_CONTEST_IDS is used for If-Else/Loop/Array.
 */
function getDomjudgeContestIds_(config) {
  var raw = config.domjudgeContestIds || config.domjudgeContestId || "";
  return String(raw)
    .split(",")
    .map(function(value) { return value.trim(); })
    .filter(function(value, index, values) {
      return value && values.indexOf(value) === index;
    });
}

/**
 * Returns the problem identifier required by the target DOMjudge API.
 * Oldjudge's PRE contest exposes public IDs such as FCP023; the legacy
 * judgededev integration uses the numeric ID stored in Meta. A Script
 * Property can override auto-detection when another judge has different API
 * semantics: DOMJUDGE_PROBLEM_ID_FORMAT=code or internal.
 */
function getDomjudgeProblemIdentifier_(problemCode, internalId, config) {
  var requestedFormat = String(config.domjudgeProblemIdFormat || "auto").toLowerCase();
  if (requestedFormat === "code") return String(problemCode);
  if (requestedFormat === "internal") return internalId;

  var apiUrl = String(config.domjudgeApiUrl || "").toLowerCase();
  return apiUrl.indexOf("oldjudge.csbasics.in") >= 0 ? String(problemCode) : internalId;
}

/**
 * Finds the configured contest that contains a DOMjudge problem ID.
 * This avoids a fragile manual FCP-to-category mapping in the copied system.
 */
function getDomjudgeContestForProblem_(problemId, config, catalog = new Map()) {
  const contests = getDomjudgeContestIds_(config);
  const problem = String(problemId ?? '').trim();
  if (!problem || !contests.length) throw new Error('Cannot verify DOMjudge problem without an ID and contest.');

  // Only share the catalog within one validation pass. Never reuse a previous
  // execution's answer after a judge change, access failure or problem removal.
  const matches = contests.filter(contest => {
    const url = config.domjudgeApiUrl + '/contests/' + encodeURIComponent(contest) + '/problems';
    if (!catalog.has(url)) {
      let response;
      try {
        const options = createGetRequestOptions(createDomjudgeAdminAuthHeaders(config));
        options.followRedirects = false;
        response = makeDomjudgeRequest(url, options);
      } catch (_) {
        throw new Error('Could not verify problems for contest ' + contest + ' (request failed).');
      }
      if (!response || !response.success) {
        throw new Error('Could not verify problems for contest ' + contest + ' (HTTP ' + (response?.code || 'unknown') + ').');
      }
      if (!Array.isArray(response.json) || response.json.some(p =>
        !p || !['string','number'].includes(typeof p.id) || !String(p.id).trim())) {
        throw new Error('Could not verify problems for contest ' + contest + ' (invalid response).');
      }
      catalog.set(url, new Set(response.json.map(p => String(p.id))));
    }
    return catalog.get(url).has(problem);
  });
  if (!matches.length) throw new Error('Problem ' + problem + ' is not present in configured contests: ' + contests.join(', '));
  if (matches.length > 1) throw new Error('Problem ' + problem + ' exists in multiple configured contests: ' + matches.join(', '));
  return matches[0];
}

/**
 * Submits code to DOMjudge using the centralized API utility.
 * 
 * @param {string} code - The code to submit
 * @param {string|number} problemId - The problem ID
 * @returns {string} The submission ID if successful, empty string otherwise
 */
function submitToDomjudge(code, problemId, route) {
  // Get configuration values
  const config = route ? route.config : getConfiguredDomjudge_();
  let contestId;
  try {
    contestId = route ? route.contestId : getDomjudgeContestForProblem_(problemId, config);
  } catch (error) {
    logEvent("DomJudge contest routing error: " + error.message, getConfig().logLevelError);
    return "";
  }
  const languageId = config.domjudgeLanguageId;
  const filename = config.domjudgeSolutionFilename;
  const teamId = config.domjudgeTeamId;
  const domjudgeUrl = config.domjudgeApiUrl;
  
  // Prepare file for submission
  const codeBlob = Utilities.newBlob(code, 'text/x-python', filename);
  const zipBlob = Utilities.zip([codeBlob], config.domjudgeZipFilename);
  const encodedZip = Utilities.base64Encode(zipBlob.getBytes());
  
  // Create submission URL
  const url = createDomjudgeSubmissionUrl(domjudgeUrl, encodeURIComponent(contestId));
  
  // Ensure problemId is properly formatted (numeric if possible)
  const parsedProblemId = !isNaN(problemId) ? Number(problemId) : String(problemId);
  
  // Create submission payload
  const payload = {
    problem_id: parsedProblemId,
    language_id: languageId,
    files: [
      {
        filename: config.domjudgeZipFilename,
        data: encodedZip,
      },
    ],
  };
  if (teamId) payload.team_id = teamId;
  
  // Create request headers and options
  const headers = createDomjudgeStudentAuthHeaders(config);
  const options = createPostRequestOptions(headers, payload);
  if (route) options.followRedirects = false;
  
  // Make the API call using the centralized utility
  const response = makeDomjudgeRequest(url, options);
  
  // Process the response
  if (response.success) {
    logEvent("Successfully submitted. Judge ID: " + response.json.id, getConfig().logLevelDebug);
    console.log("Submission successful: " + JSON.stringify(response.json));
    return response.json.id;
  } else {
    logEvent("DomJudge Error: " + response.code + " - " + response.body, getConfig().logLevelError);
    return "";
  }
}
