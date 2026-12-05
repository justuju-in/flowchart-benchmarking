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
