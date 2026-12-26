# Flowchart evaluation and benchmarking

This bound Google Apps Script turns uploaded flowcharts into Python code, saves the code in Drive, submits it to the configured DOMjudge contest and records the verdict. Benchmark runs use fixed datasets so Gemini and OpenAI can be compared fairly.

## Start safely

1. Clone this repository and start from the reviewed staging branch:

   ```bash
   git clone https://github.com/justuju-in/flowchart-benchmarking.git
   cd flowchart-benchmarking
   git switch staging
   git pull --ff-only origin staging
   git switch -c feature/my-benchmark-change
   ```

2. Create your own DEV spreadsheet and its bound Apps Script project. Copy the required data tabs, with permission. Do not test against the original evaluation project.
3. Install Node.js, the Apps Script `clasp` CLI, and sign in using `clasp login`.
4. Create an ignored `.clasp.local.json` in this checkout. Put your own DEV Script ID in it:

   ```json
   {"scriptId":"YOUR_PERSONAL_DEV_SCRIPT_ID","rootDir":"."}
   ```

   The tracked `.clasp.json` identifies the existing shared test project. Never change or use that target by accident. With clasp 3.x, use the local project override:

   ```bash
   clasp --project .clasp.local.json push
   ```

5. In your DEV Apps Script **Project Settings → Script Properties**, configure the properties below. Values stay in Google Script Properties. Do not put secrets in this repository, a Sheet cell, screenshot or chat.
6. Run local tests, push to your personal DEV project, and test the fixed pilot. Keep the saved Run IDs and results.

   ```bash
   node --test tests/*.test.cjs
   clasp --project .clasp.local.json push
   git add YOUR_CHANGED_FILES
   git commit -m "Describe the reviewed change"
   git push -u origin feature/my-benchmark-change
   ```

7. Open a pull request to `staging`. Include the test results and any live verification gaps. Merge reviewed changes only. Notify the team before updating the shared Apps Script.

## Script Properties

| Property | Purpose |
| --- | --- |
| `BENCHMARK_SPREADSHEET_ID` | The intended DEV benchmark workbook ID. A bound menu can pin its own workbook. |
| `EVALUATION_SHEET` | Common Form result tab, such as `EvaluationSubmissions`. |
| `SOURCE_RESPONSE_SHEET` | The exact Form response tab name. |
| `EVALUATION_PROVIDER` | `gemini` or `openai`; omitted means Gemini. |
| `GEMINI_API_KEY` | Gemini secret. |
| `GEMINI_MODEL` | Shared Gemini model ID; the legacy Form override remains supported. |
| `OPENAI_API_KEY` | OpenAI secret. An existing saved key does not need to be added again. |
| `OPENAI_MODEL` | The exact approved OpenAI model available to the account. Existing configuration is retained. |
| `EVALUATION_REASONING_LEVEL` | Optional Form setting. `default` sends no reasoning override. |
| `BENCHMARK_MODEL_OPTIONS` | Optional JSON object with `gemini` and `openai` arrays for the benchmark model dropdown. |
| `OPENAI_MODEL_CAPABILITIES` | Optional JSON mapping exact approved model IDs to supported reasoning levels. Unknown/non-reasoning models offer `default`; do not guess unsupported settings. |
| `DOMJUDGE_BASE_URL` | Approved DOMjudge API base URL. |
| `DOMJUDGE_CONTEST_ID` / `DOMJUDGE_CONTEST_IDS` | The intended contest or configured contest list. |
| `DOMJUDGE_USERNAME`, `DOMJUDGE_PASSWORD` | Submission account credentials. |
| `DOMJUDGE_ADMIN_USERNAME`, `DOMJUDGE_ADMIN_PASSWORD` | Optional separate polling credentials. |
| `DOMJUDGE_TEAM_ID`, `DOMJUDGE_LANGUAGE_ID` | Existing contest/team/language setup, normally Python 3. |
| `DOMJUDGE_PROBLEM_ID_FORMAT` | Use the verified public FCP identifier setting for Oldjudge, not an assumed numeric Meta ID. |
| `BENCHMARK_SET_B_SOURCES` | Optional explicit JSON source list: spreadsheet ID, exact source tab name, and optional reference tab for numeric-to-FCP mapping. |
| `BENCHMARK_PRICING_TIER` | Approved pricing tier; default `standard`. |

Keys and provider choice are separate. Adding a key does not deploy code or change the selected provider.

## Fixed datasets and review

- `BenchmarkPilotV1` contains 5–10 saved files and always runs in full.
- `BenchmarkSetA` and `BenchmarkSetB` also run in full. There is no arbitrary sampling control.
- Set A/Set B have no required total size or per-problem quota. No size-policy property is required; legacy `BENCHMARK_SET_A_POLICY` values are ignored. A comparison cycle uses the same approved selection in both runs.
- Before full Set A/Set B, approve actual file logic and expected verdicts. Source-row matching is not human logic review.
- **Prepare dataset review worksheet** creates pending review rows. It does not fill expected verdicts or invent approvals.
- Set B candidate import keeps source tab/row, issue, RCA and debugging notes. Only named, reviewed, approved candidates can be appended to fixed Set B. Existing core rows are retained.
- Every new run saves its dataset hash, immutable file IDs, prompt text/hash/version, mapping version, provider/model/reasoning and judge context. Queueing uses this receipt, not whatever rows the source tab contains later.
- Legacy runs without receipts remain historical records. Do not rewrite or recreate their submissions to make them appear comparable.

## Normal benchmark flow

Read [the workflow guide](manual/benchmark-workflow.md). Use **Benchmark Runner → Start benchmark run**, choose a fixed dataset and provider/model, create the run, queue it and validate it. Then process it automatically or use Generate → Submit → Poll for the same Run ID.

For the current implementation boundaries and remaining work, read the [team handover](docs/benchmark-team-handover.md). The [team acceptance checklist](manual/team-acceptance-testing.md) records each action, expected result and required evidence; it is not a completed live-test report.

The OpenAI adapter uses image input for image files and file input for PDFs. An incomplete/refused response is never submitted as code. A non-reasoning model such as the existing GPT-4.1 configuration cannot use Low/Medium/High; use `default` or select a verified reasoning-capable model. No model is silently substituted.

Automation advances one external operation per scheduled tick. Its polling deadline belongs to each item and survives pause/resume. The previous run-wide two-hour cutoff is removed. Runtime can therefore be much longer than a small pilot: do not assume a 200-item run will finish in one or two hours under the conservative one-operation-per-minute schedule.

## Pricing and reports

`ModelPricing` starts with Model, Input USD per 1M, Output USD per 1M, Price verified date and Source URL. Optional governance columns are Effective Date, Expiry Date, Min Input Tokens, Max Input Tokens, Approved, Version, Pricing Tier and Cached Input USD per 1M. Use Sheet dates or YYYY-MM-DD in the workbook timezone. Both date and input-token limits are inclusive. Blank expiry and token limits leave that side open. The latest applicable effective date wins. Tied rates or no match leave cost unknown. If Approved exists, only explicitly approved rows are used. Maintain historical versions by appending rows rather than silently changing old rates.

OpenAI output usage includes reasoning tokens; they are billed once. Missing rate/usage is unknown, never a claimed zero. Each generated item saves its pricing snapshot. Run totals stay unknown when any item cost is missing; dashboards show known cost and missing-item counts separately. These are estimates, not provider invoices.

Two completed runs compare only when dataset, prompt and mapping/judge receipts match. Items align by File ID + FCP code. The report includes all six classifications and totals. Refresh/Create New creates a new report version and preserves the old one. CSV export works from a dashboard, run summary, comparison, error view or result tab. PDF export and extra providers are not part of this change.

## Safe retry and completion

Use the Error/Retry view. With an existing submission ID, retry only polls it. A generation failure can be retried after its cause is fixed. An ambiguous submission without an ID requires checking the judge and recording a named reviewer, `APPROVE_RESUBMIT` and a reason before resubmission. Retry actions are logged. No automatic blind resubmission occurs.

Parent status and first finish time are updated from child states. Completion is recorded once with item/error counts and result/dashboard links. Old records and prior report snapshots are preserved.

## Shared deployment, receipts and rollback

Read [deployment verification](docs/deployment.md). Do not use raw `clasp push` against the shared target without reviewing the source and its live drift. The deployment helper backs up live code, refuses unexpected live-only files or post-review drift, and verifies every source file after push. It never reads or changes Script Property values or Sheet rows.

## Verification boundary

Local mocked tests verify payloads, state transitions, receipts, cost and report logic. They do not prove API credit, current model availability, judge access, file contents or human dataset correctness. Complete the same fixed pilot on Gemini and OpenAI, compare the runs, then obtain approval before a full Set A run.

## Choose a model for one Form submission

The existing Google Form is unchanged. New evaluation entries wait at `AWAITING_MODEL`. In the evaluation destination tab, choose one value in **Choose Model** in column E, immediately after **Upload your Flowchart**. **Status** follows in column F. Existing result values move with their columns. The installed edit handler generates code with that exact provider/model, saves it, submits it to DOMjudge and starts verdict polling. Do not copy rows, fill provider fields or type `NEW`. The menu **Flowchart Evaluation → Choose model for selected flowchart** focuses the dropdown on an existing row.

Choices come from configured Gemini/OpenAI model IDs, including `BENCHMARK_MODEL_OPTIONS` when supplied, and only providers with a saved API key appear. A saved key does not prove access or account credit. API errors appear in **Error Message**, with no silent provider fallback. Keys never appear in choices.

Selecting another model on a finished row creates a separate result and retains the original code, submission ID and verdict. Duplicate edit delivery does not submit twice. After an error has been investigated and corrected, clear that failed row's model choice and select the model again to request a separate retry. Inspect any uncertain judge submission before retrying it.

The existing authorized Form/pipeline execution installs the edit trigger and refreshes dropdowns automatically. A busy edit is retained for the periodic pipeline. Interrupted generation/submission becomes an explicit error instead of blindly repeating a potentially billed request. New code must be source-synced first; an ordinary Form submission then validates the actual installed flow. Deployment and mocked automated tests alone do not prove a live provider request succeeded.
