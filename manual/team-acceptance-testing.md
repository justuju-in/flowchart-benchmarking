# Team acceptance testing: existing benchmark datasets

Yeh plan existing datasets ke liye hai. Set A ya Set B mein problems add nahi karne; Set C nahi banana. Testing start karte waqt exact existing row/item count aur distinct problem count alag note karna. Har stage ka result samajhkar next stage par jaana hai.

## 1. Teen logon ka role

- Operator: ek person hi menus/buttons chalaye.
- Reviewer: original flowchart, generated code, expected behaviour aur judge result verify kare.
- Recorder: before/after values, links aur Pass/Fail/Blocked note kare.

Same Run ID par simultaneous manual actions mat chalana. Automatic worker active ho to manual generate/submit/poll use nahi karna. Doosre person ka NEW run latest ho sakta hai; queue karne se pehle exact run check karna.

## 2. Har test ka record format

Test ID | Feature | Workbook/project | Dataset/version | Provider/model/reasoning | Run ID | Item/File ID | Before | Action | Expected | Actual | Pass/Fail/Blocked | Code link | Judge submission link/ID | Screenshot/evidence | Tester | Reviewer | Date

Blank ya untested ko Pass nahi likhna. Bug par expected aur actual dono likhna. Keys/passwords ko evidence ya chat mein include nahi karna.

## 3. Preflight: paid run se pehle

| Step | Kya karna hai | Kya dekhna hai |
| --- | --- | --- |
| P01 | Intended DEV/test Sheet aur bound Apps Script kholo | Sahi workbook title/link aur project; production se mix na ho |
| P02 | Existing A/B aur pilot ko dekho | Actual flowchart rows aur distinct FCP problems alag count; source tabs unchanged |
| P03 | Source/version confirm karo | Reviewed repository code aur intended Apps Script same version par; menu visible hona akela proof nahi |
| P04 | Editor mein read-only benchmarkRuntimeInfo check karo | Workbook, provider/model, key-presence booleans aur feature flags expected; secret values nahi |
| P05 | Existing pilot verify karo | 5–10 fixed items; same file IDs dono providers ke liye; recreate/change nahi karna |
| P06 | Keys/settings ki presence check karo | Saved keys dobara add nahi; valid model/account, supported reasoning; key present hona working ka proof nahi |
| P07 | Judge route check karo | Intended judge server, contest, public FCP mapping, language aur submission permission; wrong/missing problem par clear error |
| P08 | Pricing check karo | Approved model/tier, dates, context ranges; missing rate par blank/unknown expected |
| P09 | Coding-gap report review karo | Size quota fix already merged; remaining judge validation/polling, comparison provenance, pricing boundaries aur status fixes verify karo; full-run throughput measure karo |

P01–P08 read-only/configuration review abhi ho sakta hai. New paid/judge acceptance run remaining coding blockers aur team approval clear hone ke baad hi karo. Remote clasp error ka matlab normal menu bhi fail hai aisa assume nahi karna; dono execution routes alag hain.

## 4. Pehle ek item ka manual flow samjho

Existing fixed pilot ke run ko use karo. Pilot ka size one karne ke liye dataset ya sample setting mat badlo; hum pehle uske ek item ko process karenge.

| Step | Action | Before | Expected after |
| --- | --- | --- | --- |
| M01 | Benchmark Runner → Start benchmark run… | Baseline/source tabs note hain | Dataset, provider, model aur reasoning dialog dikhe |
| M02 | Existing fixed pilot, Gemini aur supported reasoning select karke Create run | Naye result items nahi | BenchmarkRuns mein unique NEW run aur chosen settings/snapshot; create aur queue separate actions hain |
| M03 | Run ID aur selected settings note karo | Chosen NEW run verify | Dataset/File IDs/prompt version recorded; FCP number ko Run ID na samjho |
| M04 | Queue latest NEW run | Intended run latest NEW hai | Pilot ke exactly N result rows QUEUED; code URL, judge ID aur new verdict blank |
| M05 | Validate a run… | No generated code or judge submission | Links/formats, snapshot, mapping aur judge availability checked; validation se code generate ya submit nahi hona chahiye |
| M06 | Generate next item for Run ID… | First item QUEUED, output fields blank | GENERATED; generated code URL, actual model/provider, input format, time/tokens aur pricing evidence available as supported |
| M07 | Generated Code URL kholo aur original flowchart se compare karo | Original flowchart + generated file | Inputs, variable initialization, yes/no branches, loop update aur output text match; AI ne original logic silently fix na kiya ho |
| M08 | Submit next generated item for Run ID… | GENERATED, judge ID blank | JUDGE_SUBMITTED aur exactly one new submission ID; new verdict initially pending/blank ho sakta hai |
| M09 | Judge UI mein wahi submission verify karo | Saved submission ID noted | Correct problem, Python language, generated code aur judge result; neighbouring ID ko apna result na maano |
| M10 | Poll next verdict for Run ID… | Same existing submission | Pending ho to state remains pending; final par same ID ke saath VERDICT_READY + final verdict |
| M11 | Poll/retry boundaries check karo | Existing ID saved hai | Pending case mein sirf polling; duplicate submission nahi. Final item par repeat action doosra item process kar sakta hai, isliye before/after IDs check karo |

AC means available judge tests passed. WA means output mismatch. RTE means program runtime par fail hua. TLE means allowed runtime exceed hui. Inmein se koi verdict akela flowchart conversion faithful hone ka proof nahi hai. Different problem ka flowchart intentionally submit karne par failure expected ho sakta hai, lekin exact WA/RTE/TLE generated code aur test inputs par depend karega.

## 5. Same run ke remaining items automatically complete karo

| Step | Action | Expected |
| --- | --- | --- |
| A01 | Manual actions stop; Process run automatically… mein same Run ID do | Ek active worker; already completed item re-generate/re-submit na ho |
| A02 | Status transitions observe karo | Remaining items QUEUED → GENERATED → JUDGE_SUBMITTED → VERDICT_READY, ya clear terminal error |
| A03 | Mixed progress par parent dekho | Processing start hone ke baad RUNNING; queued items rehne se misleading all-QUEUED display nahi |
| A04 | DEV run ko Stop automatic processing se pause karo | Naye external operations stop; existing code, IDs aur verdicts remain |
| A05 | Same Run ID resume karo | Existing IDs poll hon; already submitted code duplicate submit na ho; per-item polling history retain ho |
| A06 | Completion check karo | All final rows par COMPLETED; mixed terminal errors par documented COMPLETED_WITH_ERRORS; all failures par FAILED; stale RUNNING nahi |
| A07 | Start/finish aur elapsed time record karo | Finish time ek baar saved; refresh par purani finish time rewrite nahi |

Current scheduler one operation per minute karta hai; actual live throughput abhi measure nahi hui. Small pilot complete hone ka measured time record karo; full dataset ka 1–2 hours assume mat karo. Parallel workers bana kar speed test mat karo.

## 6. Same fixed pilot OpenAI par

1. Pehle pilot ka current File ID list aur dataset/prompt version record karo.
2. Start benchmark run mein wahi pilot, OpenAI aur approved available model choose karo.
3. Reasoning sirf supported setting lo. Non-reasoning model par default valid hai; Low/Medium/High force nahi karna.
4. Naya Run ID banao, exact intended run queue karo, validate karo aur process karo.
5. Saved provider/model/version/effort ko verify karo. Key ka saved hona request successful hone ka proof nahi.
6. Har item ka generated-code URL, same original File ID, new submission ID aur final verdict verify karo.
7. Gemini ka baseline/source result overwrite nahi hona chahiye. Dono runs alag records hain.
8. Same image/PDF inputs dono providers ko milen. Agar current pilot mein dono formats nahi hain, coverage gap record karo; pilot ko beech test cycle mein silently change mat karo.

## 7. Comparison, dashboard, notification aur CSV

| Test | Action | Expected |
| --- | --- | --- |
| R01 | Compare two runs… mein completed Gemini/OpenAI runs do | Same dataset, File ID + FCP, compatible prompt, judge environment aur mappings checked |
| R02 | Har comparison pair manually verify karo | AC/Accepted same; WA/Wrong Answer same; baseline context only |
| R03 | Six classification totals count karo | SAME_VERDICT, AC→WA, WA→AC, OTHER_CHANGED, NOT_RUN, NOT_COMPARABLE; sum exactly manifest/item coverage se match |
| R04 | Incomplete/different-dataset runs ka negative comparison DEV mein try karo | Clear block; misleading report nahi |
| R05 | Same report dobara request karo | Refresh/Create New choice; previous report preserved |
| R06 | Create/Refresh benchmark dashboard | Provider/model/reasoning/dataset grouping, correct AC/WA/errors, average measured time, token total, known/missing costs |
| R07 | Completion notification dekho | One in-sheet record per completed run; item/error counts aur result/dashboard links correct |
| R08 | Notification refresh repeat karo | Same completion ka duplicate record nahi; email automatically bhejne ka promise nahi |
| R09 | Desired report tab active karke Download active benchmark report as CSV | CSV file download; correct headings, exact row count, quotes/comma/newline text, special characters aur totals preserved |
| R10 | Reviewer fields mein DEV test comment save/refresh karo | Reviewer/comment/decision/reason persist; source code ya judge verdict automatically change nahi |

## 8. Failure/recovery tests: sirf isolated DEV mein

Shared credentials, active dataset ya real accepted results ko tod kar test nahi karna. Aise tests separate copy, controlled fixtures ya approved test data se karo.

| Case | Expected behaviour |
| --- | --- |
| Duplicate URL/File ID | Run validation block; duplicate judge submission nahi |
| Missing FCP/Meta/baseline/link | Actionable error; record silently skip nahi |
| Problem missing from selected contest | Validation block, including single-contest setup |
| Source file inaccessible/empty/oversize/unsupported | Clear generation/validation error; no code/judge ID fabricated |
| Invalid/expired key, no credit, model unavailable | Clear provider failure; no success result fabricated |
| OpenAI refusal/incomplete response | No generated code accepted/submitted |
| Provider/network failure after request | Error retained; retry cause inspect; unknown state ko success nahi |
| Judge pending | Existing ID remains; polling only |
| Judge response lost after submit | Inspect judge before approved retry; no blind resubmission |
| Existing judge ID on retry | Same submission poll; no second POST |
| Per-item timeout/resume | Existing ID, polling attempts and error retained; no global run-wide timeout |
| Judge/contest/Meta change after submit | Poll frozen original context or safely stop; wrong environment verdict save nahi |
| Different judge URLs for compared runs | Report block ya explicit non-comparable provenance; false fair comparison nahi |
| Missing/expired/out-of-range price | Cost unknown or correct applicable rate; zero/stale guessed rate nahi |
| Partially processed run | Parent RUNNING; completion sirf all terminal items ke baad |
| Interrupted generation/submission | Explicit review state; artifact/ID inspect before safe recovery |

## 9. Actual manual review ka kaam

Reviewer original flowchart aur generated code dono khole. Normal input, edge input aur loop termination trace kare. Mismatch ko classify kare: original flowchart logic, model conversion, input/output format, judge test/mapping, ya insufficient evidence. Historical AC ko blindly expected verdict copy nahi karna.

Dataset approval worksheet mein Expected Verdict, Reviewer, Decision, Reason aur Reviewed At fill hon. Ambiguous case PENDING/REJECTED rahe. Item replace ho to previous approval reuse nahi karna. Run-level manual review fields aur dataset approval worksheet do alag purposes hain.

## 10. Existing Set B aur full Set A acceptance

Small fixed pilot aur coding/recovery checks pass hone ke baad existing Set B ke eight cases ka full run karo; per-item evidence verify karo. Uske baad existing approved Set A ko full run karo, actual item count ke saath. Naya 200-item target ya Set C introduce nahi karna.

Final sign-off ke liye:

- Intended existing dataset aur exact item identity/count verified.
- Every successful item has generated-code link, one correct judge submission ID aur final verdict.
- Error cases separately recorded/reviewed; failure ko correct count mein include nahi kiya.
- Same pilot Gemini aur OpenAI par tested, comparison totals manually checked.
- Price evidence approved; missing costs clearly visible.
- Dashboard, CSV aur one-time notification verified.
- Recovery tests mein duplicate submission/data loss nahi.
- Actual throughput measured; team ne expected duration accept ki.
- Three-person evidence sheet mein Pass/Fail/Blocked aur final reviewer sign-off recorded.

Current automated suite: 104 tests pass; full-size quota removal tested independently. Yeh testing plan hai, completed live-test receipt nahi. Abhi live paid runs ya final acceptance is audit mein execute nahi kiye gaye.
