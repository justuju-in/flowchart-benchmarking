# Approved combined work list: implementation progress

Status date: 26 December 2026. This branch is the reviewed-development integration of current staging and the existing CSV/manual-review branch. No task is called live-complete on the basis of mocked tests alone.

| ID | Task | Current status |
| --- | --- | --- |
| P0-1 | One source of truth: staging/live | Runtime drift audited; deployment tooling and final sync pending |
| P0-2 | Existing CSV/manual-review merge | Existing implementation merged into this development baseline; 39 regression tests passed at merge |
| P0-3 | OpenAI hardening | Implemented and mocked tests pass: refusals/incomplete output, model-specific reasoning, PDF input, metadata and legacy load order |
| P0-4 | Cost calculation | Implemented and tested: output billed once, unknown costs retained, effective/versioned pricing receipts |
| P0-5 | Automatic polling timeout | Implemented and tested: per-item durable timers, 150 ready verdicts all collected, resume keeps existing submission IDs |
| P0-6 | Parent run status | Implemented and tested: final statuses, cost completeness, immutable first finish time, safe summary refresh |
| P1-1 | Comparison hardening | Implemented and tested: immutable identities, receipts, completed runs, six classifications/totals, versioned report refresh |
| P1-2 | Set A policy and version | Snapshot/version implementation done; waiting for user decision: 25x8 or 40x5; dataset rows unchanged |
| P1-3 | Actual manual dataset review | Review worksheet/approval gates implemented; waiting for named human reviewer and actual signed reviews |
| P1-4 | Set B expansion | Candidate import/approval and append-only expansion implementation done; exact sources and reviewed candidate content still required |
| P1-5 | Dataset/judge validation | Code validates identities, baseline, Meta/config drift, file types/sizes and contest routing; live full-dataset acceptance pending |
| P2-1 | Error/retry view | Implemented and tested; ambiguous submissions require named approval, existing IDs are polled only |
| P2-2 | Dashboard upgrade | Implemented and tested: grouped results, averages, known/missing cost, immutable snapshots |
| P2-3 | Completion notification | Implemented and tested: one record per run, item/error counts, result/dashboard links, unknown cost |
| P2-4 | Workflow Guide update | Repository guide updated; shared-sheet guide alignment pending |
| P2-5 | Repository README | Done in development: setup, personal clasp target, secret handling, tested merge and deployment/rollback instructions |

## Acceptance gate

After P0 and P1 are complete: same fixed pilot on Gemini, same fixed pilot on OpenAI, compare both runs, then the approved full Set A. Real API/judge tests cannot be claimed from mocks. Do not start paid/full runs while policy and manual approvals are unresolved.

## Human inputs already requested

1. Set A policy: current 40 problems x 5 or document 25 problems x 8.
2. Named reviewer for expected verdicts and manual approval.

No API key should be pasted in this file or shared in chat.

## Latest local verification

96 tests pass, including both Gemini and OpenAI fixed five-item end-to-end mocked runs. All Apps Script source files load together without a provider request. CSV browser-script tests cover a real BOM and preserved less-than signs. A 150-item polling simulation collects all available verdicts. No paid live run has been started.
