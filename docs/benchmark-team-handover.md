# Benchmark implementation handover — 26 December 2026

User direction: remaining implementation is being handled by Rani. Preserve existing Set A and Set B; do not add problems, create Set C, or force any fixed dataset size. Coordinate shared deployments so one person's live work is not overwritten.

## Code already integrated

Current staging includes Rani's pilot/automation history, Shanti's OpenAI/provider/automation work, the existing CSV/manual-review integration and the reviewed hardening changes. Fixed Set A size quotas were removed through the merged **Remove fixed benchmark dataset size quotas** change. Set A/Set B now run their entire approved selection at its actual count. Legacy size-policy properties are ignored; no source rows or historical submissions were changed.

104 automated tests pass. New size tests cover 1, 8, 37, 150 and 237 approved items, legacy policy values, unchanged source data, full-selection queueing and required reviewer approvals. This is automated-test evidence, not live paid acceptance.

## Five coding gaps remain

| Gap | Current behaviour/evidence | Required outcome |
| --- | --- | --- |
| Single-contest question validation | `getDomjudgeContestForProblem_` returns the only configured contest without checking problem availability. An isolated check returned a contest for a non-existent problem with zero provider reads. | Read-only API validation for single and multiple contests. Distinguish absent problem from unavailable API/authentication. |
| Polling judge provenance | `pollOneBenchmarkVerdict_`/`pollJudgement` use current configuration and mappings; a changed-judge fixture still polled and saved a verdict. | Use the original saved submission environment/contest/problem identity or stop safely. Do not invalidate an accepted result just because a generation prompt changed. |
| Comparison judge provenance | Comparison checks dataset/prompt/contest/mapping version but does not include saved Judge Base URL/Mapping Format. Different-judge fixtures were accepted. | Validate environment and mapping semantics; same contest label on two servers is insufficient. |
| Pricing validity boundaries | Rate selection checks model, effective date, optional approval and service tier, but not expiry/input-context range. An expired/out-of-range fixture still produced a cost. | Enforce applicable date and token-context ranges. Missing/ambiguous valid rate remains unknown, not zero. |
| Parent RUNNING status | One final item plus one queued item still derives QUEUED. | Distinguish an untouched full queue from mixed active processing; retain correct terminal/error counts. |

Reproductions above were isolated local fixtures and did not issue real provider/judge requests. Existing tests do not cover all these cases; add regression coverage with each fix. Do not reimplement the existing OpenAI adapter or CSV feature.

## One performance verification remains

`benchmarkAutomationTick` currently permits one external operation per minute. Generation, submission and polling are separate operations. The static minimum schedule is about 3N ticks for N items when every verdict is ready on its first poll. This is not a measured live failure or a dataset-size limit. Measure the full workflow and agree the expected duration before deciding whether worker batching/interleaving is needed. Keep duplicate-submission protection, durable state and Apps Script limits intact.

## Four setup/review/acceptance workgroups remain

1. Approve/configure model pricing with official source, tier, effective dates and applicable context range. Keep secrets out of source; existing saved keys do not need duplicate entries.
2. Review the existing flowcharts and record expected verdict, named reviewer, decision, reason and date. Historical judge AC alone does not prove faithful conversion.
3. Verify the intended live test project and actual menu/editor execution; refresh source identity after reviewed deployments and keep the setup/status guide accurate. Remote `clasp run` returned a storage NOT_FOUND error despite successful source sync. API-executable deployment is not required just to use ordinary Sheet menus; do not treat remote execution setup as a mandatory new feature.
4. Perform team acceptance: same fixed pilot on Gemini/OpenAI, compare completed runs, verify dashboard/CSV/review/one-time in-sheet notification, errors/retries/stop-resume, then existing Set B and approved full Set A. Record pass/fail/blocked evidence and sign-off.

There are **10 pending workgroups** after the size fix: five coding fixes, one speed verification and four setup/review/testing groups. This is a grouping of work, not a count of individual test cases.

## Testing and deployment references

- [Full step-by-step team testing checklist](../manual/team-acceptance-testing.md)
- [Normal benchmark workflow](../manual/benchmark-workflow.md)
- [Setup and configuration](../README.md)
- [Backup, drift-checked deployment and rollback](deployment.md)
- [Implementation progress and limits](task-progress.md)

Do not copy raw personal data, API keys or credentials into Git. Clasp pushes source, not Google Sheet rows or Script Property values. Shared-sheet data copying needs an exact source/destination and must preserve existing records.
