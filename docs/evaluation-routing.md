# Evaluation results routing

All new form submissions use the shared Gemini default, `gemini-3.8-flash`.
`GEMINI_MODEL` in Script Properties can change the model for the whole project.
The existing `FORM_EVALUATION_GEMINI_MODEL` setting remains supported when
`GEMINI_MODEL` is absent; the shared `GEMINI_MODEL` setting takes precedence.
The same setting applies to shared and personal results. Saved benchmark runs
keep the model originally selected for that run; new runs default to this setting.

User-specific details belong in the source workbook's `EvaluationDestinations`
tab, not in functions or source code. This tab has four columns, in this order:

| Email Address | Destination URL | Enabled | Last Error |
| --- | --- | --- | --- |
| reviewer@example.org | Google Sheets tab link containing `gid` | TRUE | Written by the script |

Use the exact email collected by the Form. Matching ignores spaces around the
email and letter case. Each enabled email must have only one registration.
A destination can be a tab in the source workbook or a different spreadsheet.
The account running the automatic trigger needs edit access to that destination.
Sharing a link alone does not grant access. Other users can see a personal tab
if they already have access to its workbook; routing does not change sharing.

With no enabled registration, a response goes to `EVALUATION_SHEET` from Script
Properties, or `Master` when that property is absent. An enabled registration
with an invalid link, missing tab, incompatible headers, or denied access raises
an error. It never silently redirects the response to the shared results tab.
The original Form response is preserved. Routing errors appear in `Last Error`
and as a note on the Form response's timestamp cell. Existing destination data
is preserved. An empty destination is initialized with evaluation headers.

The handler locks and checks response fields before appending a result. Repeated
trigger delivery does not add a second row for the same response. The automatic
pipeline runs generation, DOMjudge submission, and verdict polling for each
unique destination. Meta and Form response matching stay in the source workbook.
Code-generation failures mark the result `ERROR`, with a note on the Status cell.
No previous code links, submission IDs, or verdicts are cleared.

`installEvaluationTrigger` is the generic one-time setup function. An authorized
Form-submit trigger also ensures the generic processing timer exists on the next
real response. It replaces obsolete person-named processing timers owned by that
same account. Google only exposes the current account's installed triggers, so
another owner's obsolete trigger may need removal by that owner.

`queueEvaluationModelComparison` is optional. Open a registered or common results
tab first. It appends comparison rows for completed submissions made with a
different model, retaining the old submission, verdict, and code link as baseline
fields. It does not overwrite baseline rows or automatically replay historical
submissions when the shared default is changed.

When code generation holds the script lock, a new Form event is deferred rather
than waiting until it times out. The recurring pipeline checks original Form
responses against saved results and recovers missing recent entries once. Its
`EVALUATION_RESPONSE_CURSOR` Script Property tracks the last checked Form row.
On first use it starts after the most recent response already represented in the
results; it does not replay unrelated copied history. An invalid destination
keeps that response pending and records an error instead of skipping it.
