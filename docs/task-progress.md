# Approved combined work list: implementation progress

Status date: 26 December 2026. This branch is the reviewed-development integration of current staging and the existing CSV/manual-review branch. No task is called live-complete on the basis of mocked tests alone.

| ID | Task | Current status |
| --- | --- | --- |
| P0-1 | One source of truth: staging/live | PR #1 merged to staging; all 36 live source files matched fresh readback after guarded deployment. Follow-up receipt records the latest exact commit. Runtime invocation still unavailable through clasp |
| P0-2 | Existing CSV/manual-review merge | Existing implementation merged through PR #1 into staging and deployed to the shared test Script ID |
| P0-3 | OpenAI hardening | Implemented and mocked tests pass: refusals/incomplete output, model-specific reasoning, PDF input, metadata and legacy load order |
| P0-4 | Cost calculation | Implemented and tested: output billed once, unknown costs retained, effective/versioned pricing receipts |
| P0-5 | Automatic polling timeout | Implemented and tested: per-item durable timers, 150 ready verdicts all collected, resume keeps existing submission IDs |
| P0-6 | Parent run status | Implemented and tested: final statuses, cost completeness, immutable first finish time, safe summary refresh |
| P1-1 | Comparison hardening | Implemented and tested: immutable identities, receipts, completed runs, six classifications/totals, versioned report refresh |
| P1-2 | Dataset size and version | Fixed 200-item/per-problem quotas removed. Full approved selection runs at its actual count; legacy size properties ignored. Tested 1, 8, 37, 150 and 237 items. Source rows unchanged; guarded deployment receipt determines live status |
| P1-3 | Actual manual dataset review | Shared BenchmarkDatasetReview prepared with 208 PENDING rows (Set A 200 + original Set B 8). Expected verdict/reviewer/approval not invented; actual signed human review remains pending |
| P1-4 | Set B expansion | Shared BenchmarkSetBCandidates prepared with 127 PENDING historical documented issue candidates, deduplicated by File ID + FCP. Analysis, FROM-JUN-1 and flagged_runs_vishal provenance retained. Three candidates lack an unambiguous baseline receipt. Expansion is deferred by latest user instruction: keep existing A/B, add no problems, create no Set C. Original eight fixed Set B rows unchanged |
| P1-5 | Dataset/judge validation | Code validates identities, baseline, Meta/config drift, file types/sizes and contest routing; live full-dataset acceptance pending |
| P2-1 | Error/retry view | Implemented and tested; ambiguous submissions require named approval, existing IDs are polled only |
| P2-2 | Dashboard upgrade | Implemented and tested: grouped results, averages, known/missing cost, immutable snapshots |
| P2-3 | Completion notification | Implemented and tested: one record per run, item/error counts, result/dashboard links, unknown cost |
| P2-4 | Workflow Guide update | Repository guide and shared Workflow Guide B3:B10 updated. Stage labels, owner cells and team guidance preserved |
| P2-5 | Repository README | Merged in staging: setup, personal clasp target, secret handling, tested merge and deployment/rollback instructions |

## Acceptance gate

After P0 and P1 are complete: same fixed pilot on Gemini, same fixed pilot on OpenAI, compare both runs, then the approved full Set A. Real API/judge tests cannot be claimed from mocks. Do not start paid/full runs while outstanding coding fixes and required manual approvals are unresolved.

## Human inputs already requested

1. Dataset size is user-controlled. No 200-item target or per-problem quota is required; use the existing approved A/B selections.
2. Named reviewer for expected verdicts and manual approval.

No API key should be pasted in this file or shared in chat.

## Latest local verification

104 tests pass, including both Gemini and OpenAI fixed five-item end-to-end mocked runs. All Apps Script source files load together without a provider request. CSV browser-script tests cover a real BOM and preserved less-than signs. A 150-item polling simulation collects all available verdicts. Historical reconciliation preserves unknown old completion times and records its own timestamp separately. Native sheet values/table types were read back after writes; visual browser QA remains unperformed. No paid live run has been started.

## Live verification and remaining acceptance

- PR #1: https://github.com/justuju-in/flowchart-benchmarking/pull/1 (merged). The first guarded deployment backed up the live source and verified all 36 file hashes by a fresh pull. No live-only source was removed.
- Deployment receipts and complete before/after source snapshots are retained locally under `.work/deployments/`, excluded from Git. Follow-up fixes use a new reviewed commit and deployment receipt.
- `clasp run benchmarkRuntimeInfo` returns a server NOT_FOUND/storage execution error even though authenticated source pull/push works. This is an execution-path verification gap, not evidence that a provider key is invalid. No API deployment, cloud permission or trigger setting was changed to bypass it.
- No DOMjudge submission was created by these implementation tests. Existing submission IDs, source dataset rows and historical result/verdict cells were preserved.
- No model-price rate was invented or marked approved. Current OpenAI pricing entries still need an approved source URL, effective date/version and rates before cost acceptance.
- Final live acceptance is not complete. Outstanding coding fixes, named human review, existing approved dataset selection and pricing evidence are required before the real Gemini/OpenAI pilot comparison and approved full Set A run.


## Follow-up audit gaps

The 104 passing tests do not establish final feature acceptance. Other confirmed gaps remain: single-contest existence validation, frozen-judge polling context, comparison judge provenance, pricing expiry/context-range lookup, and mixed-progress parent RUNNING status. Automation throughput needs real measurement before deciding a scheduling change. This size-only fix does not claim those gaps are resolved.
