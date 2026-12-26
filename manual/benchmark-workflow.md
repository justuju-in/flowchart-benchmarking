# Benchmark workflow

## 1. Prepare a safe DEV project

Follow the repository README. Verify the personal DEV Script ID and workbook before pushing. Keep API keys and judge credentials only in Script Properties. A saved key is reused; adding another copy is not a setup step.

## 2. Agree and review the fixed datasets

- Choose any non-empty approved Set A/Set B selection. There is no required 200-item total or per-problem quota. A run snapshots and uses every item in that selection; both comparison runs must use the same snapshot. No rows are rearranged automatically. Legacy size-policy properties are ignored.
- Use **Prepare dataset review worksheet**. A human reviews the actual flowchart logic, expected verdict, issue/reason and source evidence, then records their name, decision and date.
- Keep the eight Vishal core cases. Import additional candidates only from an explicitly configured source list. Review them before **Add approved Set B candidates**. The long-term target remains 15–50 reviewed cases.
- Keep `BenchmarkPilotV1` fixed during a test cycle. It uses all five to ten files. Do not regenerate or replace it between providers.

## 3. Configure and queue a run

1. Open **Benchmark Runner → Start benchmark run**.
2. Choose the fixed dataset, provider and exact approved model from the dropdown.
3. Choose a supported reasoning setting. Non-reasoning/unknown model profiles offer `default`. The selected supported effort is sent and recorded; it is not silently ignored.
4. Create the run and note its Run ID.
5. Use **Queue latest NEW run**. Check the item count, immutable File IDs, dataset hash, model and reasoning.
6. Use **Validate a run**. This checks snapshot/config drift, source file format/size and judge mapping. It does not generate code or submit anything.

Full Set A needs a confirmed policy and completed named manual reviews. Use the fixed pilot to test the workflow while dataset approvals are pending.

## 4. Process

Use **Process run automatically** for that Run ID. The timer handles generation, submission and verdict polling. One active run is allowed at a time. It does not resubmit an existing submission ID. Per-item polling state is stored on the result row and survives pause/resume.

The manual alternative is **Generate next item → Submit next generated item → Poll next verdict**, always for the same Run ID. If a verdict is pending, repeat only Poll.

Check generated-code URL, provider/model/version, applied reasoning, input format, usage, time, pricing receipt, submission ID, verdict and status. An incomplete/refused AI response stops at generation. PDF input uses the provider's PDF path rather than being mislabelled as an image.

A legacy queued run without immutable receipts cannot safely start new generation under a changed deployment. Preserve its results and submissions; use a new snapshotted run. A legacy active worker is paused for review instead of rewriting its queued rows.

## 5. Errors and retries

Open **Error and retry view**. Copy the exact Run ID and immutable Item ID to **Retry one reviewed error item**.

- Existing submission ID: only poll the existing submission.
- Generation error without saved code: fix the cause, then retry generation.
- Ambiguous submission without an ID: inspect the judge first. Record Reviewer, Review Decision `APPROVE_RESUBMIT`, and Review Reason before retrying. A repeated API call is not proof that the earlier submission failed.

Retry actions are preserved in `BenchmarkRetryLog`. Invalid statuses need review; do not erase existing code URLs, IDs or verdicts.

## 6. Completion and dashboard

The parent Run ID becomes COMPLETED, COMPLETED_WITH_ERRORS or FAILED from the saved child states. Existing finish times are retained. **Reconcile parent run statuses** updates parent summaries without submitting code.

A one-time in-sheet completion record contains item/error counts and links. **Refresh run summary** and **Refresh benchmark dashboard** create new snapshots. Grouped dashboard results show provider, model, reasoning, dataset version, average generation time, known cost and missing-cost counts. Earlier snapshots are retained.

## 7. Compare and export

1. Complete both runs on exactly the same fixed dataset and compatible prompt/judge/mapping receipts.
2. Select **Compare two runs** and enter the two Run IDs.
3. Check SAME_VERDICT, AC→WA, WA→AC, OTHER_CHANGED, NOT_RUN and NOT_COMPARABLE totals. Pending/error results are not model verdict changes.
4. A report Refresh creates a new version; it never silently overwrites the previous report.
5. Open the desired comparison, summary, dashboard, errors or results tab and choose **Download active benchmark report as CSV**. Review the downloaded headings, quoted cells and totals. PDF export is outside the agreed scope.

A verdict difference does not by itself establish a model defect. Review the original flowchart, generated code, expected verdict and judge tests.

## 8. Acceptance order

After P0 fixes and P1 dataset/comparison review: run the same fixed pilot on Gemini, run it on OpenAI, compare the two completed runs, then obtain approval for the full approved Set A. Do not count a failed or manually corrupted status as clean acceptance. Keep all receipts and verification gaps.

## 9. Team deployment

Start from staging, use a feature branch, test on a personal DEV project, and merge reviewed code. Before shared deployment, notify the team and use the receipt-based deployment procedure. API secrets are not part of the source push. If live code has drifted, stop and review that drift instead of overwriting it.
