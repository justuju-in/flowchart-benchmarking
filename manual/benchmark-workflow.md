# Run and compare benchmarks in the TEST spreadsheet

Use these steps after the Apps Script changes from this branch are installed in the TEST spreadsheet. Reload the spreadsheet to refresh the menu.

## Choose the input set

| Tab | Use | Items checked in the TEST sheet on 5 December 2026 |
| --- | --- | ---: |
| BenchmarkPilotV1 | Repeatable pilot with the same saved inputs | 5 |
| BenchmarkSetA | General benchmark | 50 |
| BenchmarkSetB | Flagged cases for regression checks | 8 |

When adding items to Set A or Set B, keep the existing columns in order. Check that each Drive URL identifies a distinct file within its set and that the problem code at the start of column D has a mapping in Meta. Keep the set rows in the same order while creating and queueing runs you plan to compare.

## Create and queue a run

1. Open **Benchmark Runner → Start benchmark run…**. Choose the set, Gemini model, and reasoning level.
2. For Set A or Set B, enter an item count or select **Use full set**. An item count takes that many rows from the beginning of the set. The fixed pilot always uses its five saved rows.
3. Select **Create run** and note the returned Run ID. Check the set, model, status, and sample size on its row in **BenchmarkRuns**.
4. Check that this is the last **NEW** row in **BenchmarkRuns**. Then select **Benchmark Runner → Queue latest NEW run**.
5. Filter **BenchmarkResults** by the Run ID. Verify the expected count and the problem codes and flowchart URLs. Select **Benchmark Runner → Validate a run…** and enter the same Run ID to check the mappings.

## Process and review

1. For the same Run ID, use **Generate next item for Run ID…**, **Submit next generated item for Run ID…**, and **Poll next verdict for Run ID…**. Repeat for the remaining items and allow pending judge results to finish.
2. Open **BenchmarkResults** to review item statuses and verdicts. Use **Benchmark Runner → Refresh run summary** and **Refresh benchmark dashboard** to update the summary views.
3. To compare models, create and process a second run with the same set and item count. Confirm both runs contain the same flowchart URLs in **BenchmarkResults**. Select **Compare two runs…** and enter both Run IDs. The generated comparison tab shows verdict changes and items still pending.

## Check the larger-set option

On the TEST spreadsheet, create a Set A run for 20 items and queue it. Verify 20 rows for its Run ID in **BenchmarkResults**. Repeat with **Use full set** and verify the queued count matches the current Set A count. These checks end at the queue and use spreadsheet data only.

## Process a queued run automatically

1. In the TEST spreadsheet, queue a run and confirm its Run ID and item count in **BenchmarkResults**.
2. Select **Benchmark Runner → Process run automatically…** and enter the Run ID. Approve the Google Apps Script permissions when prompted. The scheduled trigger runs as the Google account that starts it.
3. Follow the same Run ID in **BenchmarkResults**. Items move from **QUEUED** to **GENERATED**, **JUDGE_SUBMITTED**, and **VERDICT_READY**. The worker performs one external operation per scheduled execution, roughly once a minute. Pending verdicts are checked in rotation once submissions are queued with the judge.
4. On completion, check **BenchmarkRuns** for **COMPLETED** or **COMPLETED_WITH_ERRORS**. Check **BenchmarkNotifications** for the completion record and **BenchmarkDashboard** for the refreshed results.
5. To pause, select **Stop automatic processing**. Start the same Run ID to resume the remaining items. An interrupted generation or submission is marked **AUTOMATION_REVIEW_ERROR**. Inspect the Drive or DOMjudge record before taking manual action. For **VERDICT_TIMEOUT_ERROR**, use the existing submission ID to check DOMjudge.

For the first live check after deployment, queue one item from Set A. Confirm the code link, submission ID, and verdict appear for that same result row before trying a larger run. The automatic path is also covered by local tests with simulated Sheets, triggers, and processing functions.

## Use Gemini 3.8 Flash for TEST Form uploads

After installing this branch in the TEST spreadsheet's bound Apps Script project, open **Project Settings → Script properties** and add `FORM_EVALUATION_GEMINI_MODEL` with value `gemini-3.8-flash`. The setting applies to the Form evaluator in that Apps Script project, including all submitters. Projects without the setting retain the existing default. The copied-form pipeline uses individual generation when the setting is present so the same scheduled pipeline can submit the generated code and check verdicts without a separate Gemini batch poller.

1. In the TEST Form, submit one flowchart. To compare against an older result, use the same problem and image.
2. In **EvaluationSubmissions**, locate the new response by upload time and image. Verify **Model Used** is `gemini-3.8-flash`, then check **Code File URL**, **Submission ID**, and **Verdict**. **Model Version** records the version returned by Gemini when it is available.
3. Open the submitter’s filtered results tab, if one is configured, to see the same status and verdict. Older completed rows retain their recorded model and verdict.

## Integration provenance and copied spreadsheets

The integrated source retains the existing personal routing, recovery, manual
review and CSV features while including the staging Flash configuration and
Shanti's benchmark branches. `GEMINI_MODEL` takes precedence over the legacy
`FORM_EVALUATION_GEMINI_MODEL` property when both are present.

Benchmark actions resolve their spreadsheet from `BENCHMARK_SPREADSHEET_ID`,
then the active bound workbook, then the existing default. Automatic processing
pins the bound workbook before creating its timer so later executions can use
that same destination without a visible UI. Review and export actions use the
same resolver.

The copied-spreadsheet resolver and automation pinning were recovered from a
read-only Apps Script snapshot verified on 25 December 2026. A fresh read on
26 December was blocked by Google reauthentication. This Git integration does
not deploy code, install triggers or run Gemini/DOMjudge operations.
