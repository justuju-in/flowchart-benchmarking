// config.js - Centralized configuration for flowchart-judge
// All configurable variables and sheet names

var CONFIG = {
  IsBatchMode: true,
  maxRowCount: 5,
  SubmissionIdColumnName: "Submission ID",
  SubmissionTimestampColumnName: "Submission Timestamp",
  SubmissionStatusColumnName: "Submission Status",
  StatusColumnName: "Status",
  CodeFileUrlColumnName: "Code File URL",
  ProblemNumberColumnName: "Problem Number",
  TimestampColumnName: "Timestamp",
  EmailAddressColumnName: "Email Address",
  UploadFlowchartColumnName: "Upload your Flowchart",
  VerdictColumnName: "Verdict",
  ModelUsedColumnName: "Model Used",
  PromptVersionColumnName: "Prompt Version",
  GenerationTimestampColumnName: "Generation Timestamp",
  InputTokensColumnName: "Input Tokens",
  OutputTokensColumnName: "Output Tokens",
  TotalTokensColumnName: "Total Tokens",
  ResponseTimeColumnName: "Response Time (ms)",
  SafetyRatingsColumnName: "Safety Ratings",
  FinishReasonColumnName: "Finish Reason",
  CitationMetadataColumnName: "Citation Metadata",
  ModelVersionColumnName: "Model Version",
  ResponseIdColumnName: "Response ID",
  ThoughtsTokenCountColumnName: "Thoughts Token Count",
  TextTokenCountColumnName: "Text Token Count",
  ImageTokenCountColumnName: "Image Token Count",
  ImageMimeTypeColumnName: "Image MIME Type",
  promptVersion: "Production - 1st Aug 2025",
  // Status constants
  NewEntryStatus: "NEW",
  GeminiDoneStatus: "GEMINI_DONE",
  JudgeSubmittedStatus: "JUDGE_SUBMITTED",
  VerdictReadyStatus: "VERDICT_READY",
  SubmissionStatus: "SUBMITTED",
  generatedCodesFolder: "GeneratedCodes",
  masterSheet: "Master",
  // Only submissions originating from this response tab are allowed to reach
  // the test DOMjudge workflow. This keeps copied historical Master rows safe.
  sourceResponseSheet: "Form Responses 4",
  logEventSheet: "event-log",
  metaSheet: "Meta",
  geminiApiKeyProperty: "GEMINI_API_KEY", // Fixed to match your script property name
  // Select with Script Property EVALUATION_PROVIDER: "gemini" (default) or
  // "openai". Provider secrets must remain in Script Properties, never source.
  evaluationProvider: "gemini",
  openaiApiKeyProperty: "OPENAI_API_KEY",
  openaiModel: "gpt-4.1",
  openaiEndpoint: "https://api.openai.com/v1/responses",
  // DOMjudge connection details are deliberately read from Script Properties.
  // Never put test or production credentials in this repository.
  domjudgeApiUrl: "",
  domjudgeContestId: "",
  // Comma-separated test contest IDs. A submission is routed to the contest
  // that actually contains its DOMjudge problem ID.
  domjudgeContestIds: "",
  // "auto" uses FCP codes for oldjudge and numeric Meta IDs for judgededev.
  // Set DOMJUDGE_PROBLEM_ID_FORMAT to "code" or "internal" only when a
  // different DOMjudge installation requires an explicit override.
  domjudgeProblemIdFormat: "auto",
  domjudgeTeamId: "",
  domjudgeUser: "",
  domjudgePass: "",
  // gemini-2.5-pro is retired for this project. Keep this default aligned
  // with the runtime configuration in geminiConfig.js.
  geminiModel: "gemini-3.8-flash",
  geminiTemperature: 0,
  CannotProcessStatus: "CANNOT_PROCESS",
  // Use base endpoint for Gemini API with models path
  geminiEndpoint: "https://generativelanguage.googleapis.com/v1beta/models/",
  logLevelDebug: 1,
  logLevelError: 2,
  loggingLevel: 2,
  // Logging configuration
  logDateHeader: "DATE",
  logLevelHeader: "LOG_LEVEL", 
  logMessageHeader: "MESSAGE",
  logDebugString: "DEBUG",
  logErrorString: "ERROR",
  // Gemini response defaults
  defaultFinishReason: "STOP",
  domjudgeAdminUser: "",
  domjudgeAdminPass: "",
  // DomJudge submission configuration
  domjudgeLanguageId: "python3",
  domjudgeSolutionFilename: "solution.py",
  domjudgeZipFilename: "solution.zip",
  generatedCodeFileExtension: ".py",
  masterSheetColumns: [
    "Timestamp",
    "Email Address",
    "Problem Number",
    "Upload your Flowchart",
    "Status",
    "Code File URL",
    "Model Used",
    "Prompt Version",
    "Generation Timestamp",
    "Submission ID",
    "Submission Timestamp",
    "Submission Status",
    "Verdict",
    "Processing Duration",
    "Input Tokens",
    "Output Tokens",
    "Total Tokens",
    "Response Time (ms)",
    "Safety Ratings",
    "Finish Reason",
    "Citation Metadata",
    "Model Version",
    "Response ID",
    "Thoughts Token Count",
    "Text Token Count",
    "Image Token Count"
  ],
  metaSheetColumns: ["Problem Code", "Problem ID"],
  domjudgeSubmissionColumns: ["Submission ID", "Problem ID", "Verdict"],
};

function getConfig() {
  var config = Object.assign({}, CONFIG);
  var properties = PropertiesService.getScriptProperties().getProperties();
  var propertyMap = {
    EVALUATION_PROVIDER: "evaluationProvider",
    OPENAI_MODEL: "openaiModel",
    DOMJUDGE_BASE_URL: "domjudgeApiUrl",
    DOMJUDGE_CONTEST_ID: "domjudgeContestId",
    DOMJUDGE_CONTEST_IDS: "domjudgeContestIds",
    DOMJUDGE_PROBLEM_ID_FORMAT: "domjudgeProblemIdFormat",
    DOMJUDGE_TEAM_ID: "domjudgeTeamId",
    DOMJUDGE_USERNAME: "domjudgeUser",
    DOMJUDGE_PASSWORD: "domjudgePass",
    DOMJUDGE_ADMIN_USERNAME: "domjudgeAdminUser",
    DOMJUDGE_ADMIN_PASSWORD: "domjudgeAdminPass",
    DOMJUDGE_LANGUAGE_ID: "domjudgeLanguageId",
    // Allows each copied Sheet/Form test environment to use its own live
    // Google Forms response tab without changing the shared default.
    SOURCE_RESPONSE_SHEET: "sourceResponseSheet",
    // Keeps the historic Master tab intact while allowing an evaluation
    // ledger tab to be selected per copied Apps Script project.
    EVALUATION_SHEET: "masterSheet"
  };

  Object.keys(propertyMap).forEach(function(propertyName) {
    if (properties[propertyName] !== undefined && properties[propertyName] !== "") {
      config[propertyMap[propertyName]] = properties[propertyName];
    }
  });

  config.evaluationProvider = String(config.evaluationProvider || "gemini").trim().toLowerCase();
  if (["gemini", "openai"].indexOf(config.evaluationProvider) < 0) {
    throw new Error("EVALUATION_PROVIDER must be either 'gemini' or 'openai'.");
  }

  const evaluationModel = String(properties.FORM_EVALUATION_GEMINI_MODEL || "").trim();
  if (evaluationModel) {
    config.geminiModel = evaluationModel;
    // The copied-form timer processes and judges individual requests in one pass.
    // Batch jobs require a separate results poller.
    config.IsBatchMode = false;
  }

  config.domjudgeApiUrl = String(config.domjudgeApiUrl || "").replace(/\/+$/, "");
  // One shared model setting applies to common and registered result destinations.
  if (properties.GEMINI_MODEL) config.geminiModel = properties.GEMINI_MODEL;
  if (typeof EVALUATION_CONTEXT_ !== "undefined" && EVALUATION_CONTEXT_) {
    config.masterSheet = EVALUATION_CONTEXT_.sheet.getName();
  }
  // A separate admin account is optional for the copied test environment.
  config.domjudgeAdminUser = config.domjudgeAdminUser || config.domjudgeUser;
  config.domjudgeAdminPass = config.domjudgeAdminPass || config.domjudgePass;
  if (config.evaluationProvider !== "gemini") config.IsBatchMode = false;
  return config;
}
