# F-X395 naming controller independent review, GLM pass 2

Reviewer: GLM, fresh independent session ses_de742a08dffelBiKsLDpyWQ42c, host opencode, model dgx/GLM-5.3-Flash-EXL3 low. This reviewer authored none of the controller, tests, request or product and is not the interrupted author ses_de7dea971ffeYhYW2eV7ZXCXhG and not GLM B ses_de7d27692ffe7Er5tMZEmEbKsE. Review mode only. No file outside this report was written. No controller, test or product source was imported or executed. No Cargo, target or saved executable access, no process query, no cleanup, no network and no git mutation occurred. No subagent was used.

## 1. Scope, custody and frozen identities

All evidence was read from the bounded custody snapshot `.claude/scratch/F-X395-controller-review-input2-20261126` in the rdocx repository, sealed by Codex INT. The 22 ordinary members match the supplied manifest identity ad7121acb03e5777cac618cea252a7805ffac7924280abcc0287560602d4e0f0. Root authentication was consumed, not repeated. The four frozen controller inputs verified against the actual passing run are:

- CONTROLLER.py, sha256 e82b87f0007e05bce2fb6d3f0b39ea62cefa3bba3088c7ce395335d628b83c0a, 42328 bytes
- REQUEST-CORRECTED.json, sha256 4208770dc5ef32741c829610a4d3f9af227fda99e0ac0736732d25c1836464e6, 8409 bytes
- TESTS.py, sha256 fd95ab733ca942e7667872132331801769d16ce756cb97e8d504fba69556e0c3, 37705 bytes
- SOURCE-ASSERTIONS.json, sha256 c7eb70b256553d90f96b35f6fba7cd312eceb06b162d6da79878c5e1ac647130, 15613 bytes

PURE-TEST-ACTUAL.json records 29 mock fixture cases with zero failures, zero errors and zero ResourceWarning, run by the author session before interruption. These are mock outcomes only. The author's proposed HANDOVER and MANIFEST were never accepted, no author END exists, and INT sealed custody instead. The current worker identity records branch work/f-x395-codex at head 4a269acfb5cc807b8c2030f4e6f8985231f3f96f with all26FIXED and config5 identities, which are identical member by member to PROPOSED26-FIXED.json and CONFIG.json in this snapshot. That is identity proof only, not product runtime.

Governing requirements consumed verbatim: CONTRACT-EXCERPT.md (Q1042 to Q1048) and all eleven ADOPTED-REPAIRS sections Q1074 to Q1082, Q1085 and Q1086 from the one canonical plan. PRIOR-GLM-REVIEW and the two INT excerpts supply the original six defects, two smells, one nitpick and the two later main and catalogue rulings. Closure of each adopted repair was verified, and the whole current controller, request and tests were audited beyond that checklist.

Cross-checks performed as reading: REQUEST-CORRECTED.json pins the exact stage map identities e6e6f85e, 5ed2243e and d3dbb2b3 that match the frozen copies. Its images block matches PROPOSED26-OLD and PROPOSED26-FIXED for both variable files (old paragraph_properties b6ac711c at 197467, fixed a543d665 at 197487, old run_properties c11074fb at 190807, fixed d2c21fe5 at 190827). SOURCE-ASSERTIONS whole-file pins a543d665 and d2c21fe5 equal the fixed image identities, so premise binding targets reviewed fixed images as required. The two old selectors and eight fixed selectors in REQUEST-CORRECTED.json are identical to CANONICAL-REQUEST.json. Cargo path, check, build, catalogue and body vectors match the canonical grant, including the pinned absolute cargo, locked, offline and jobs 2 flags. CANONICAL-REQUEST is the actual OLD2/FIXED8 request, never the historical FIXED2.

## 2. Contract conformance summary

| Ruling | Requirement | Result |
| --- | --- | --- |
| Q1074 | false restoration verdict blocks FIXED on its own | Closed, CONTROLLER.py:703-708, fixture TESTS.py:530-546 |
| Q1075 | stage map and premise identities authenticated before trust | Closed, CONTROLLER.py:191-212 and 218-252, fixtures TESTS.py:356-387 |
| Q1076 | failed POST guard is an admission stop on both normal and exit 101 paths | Closed, CONTROLLER.py:439-448 and 787-793, fixtures TESTS.py:480-498 and 500-528 |
| Q1077 | RESULT.json written even on FIXED stage exception | Closed, CONTROLLER.py:721-733, fixture TESTS.py:694-712 |
| Q1078 | source-backed premise semantic RED, generic panic refused | Implemented, but the request frontier evidence cannot match the actual stream format, defect D1 |
| Q1079 | verified sibling staging, atomic replace, known image only swaps | Closed, CONTROLLER.py:293-328, refusal fixture TESTS.py:557-563 |
| Q1080 | fixtures for POST drift, restoration failure, phase gate | Closed, TESTS.py:480, 500, 530 |
| Q1081 | same selector generic panic refusal and premise admission fixtures | Closed, TESTS.py:577-594 and 644-668 |
| Q1082 | MockResult removed | Closed, no such declaration exists in CONTROLLER.py |
| Q1085 | main zero only for qualified OLD2 and FIXED8 with verified restoration and no active owned command | Closed, CONTROLLER.py:900-924, fixtures TESTS.py:760-787 |
| Q1086 | exit zero plus exact positive catalogue line before bodies, OLD and FIXED | Closed, CONTROLLER.py:499-512 and 802-816 and 870-884, fixtures TESTS.py:441-477 and 685-692 |
| Q1042 | bytes plus sha256 for every source26 and config5 member per stage | Closed, CONTROLLER.py:258-287 |
| Q1043 | fail closed PRE, prerequisite stops, whole image finally restore on every OLD exit | Closed, CONTROLLER.py:643-702 |
| Q1044 | one constructed child env used unchanged and observed in receipts | Closed, CONTROLLER.py:143-185, 375-378, 391-402, fixture TESTS.py:716-740 |
| Q1045 | no target filesystem operation, text only provenance | Closed, CONTROLLER.py:470-493, no target path is opened anywhere in the file |
| Q1046 and Q1048 | immutable exclusive attempt, receipts, owned accounting only, every child waited | Closed, CONTROLLER.py:110-118, 347-369, 375-378, subprocess.run waits |

## 3. Findings, defects

### D1. The request admission frontiers can never be satisfied by the actual observed stream format, so premise backed semantic RED admission is inert for the real run

- Citations: REQUEST-CORRECTED.json:62-80 (admission_frontiers), enforcement at CONTROLLER.py:563-580, actual authenticated diagnostics OLD-BODY1.stderr:3-8 and OLD-BODY2.stderr:3-12
- Contract: ADOPTED-REPAIRS-EXCERPT.md Q1078, require the actual source-backed semantic assertion and admitted-premise failure frontier for each OLD selector, and the request's own frontier notes that bind each selector to the authenticated unqualified historical stderr
- Consequence: the frontier evidence is checked by literal substring containment in the combined observed text at CONTROLLER.py:563-580. The pinned fragments were transcribed in a normalized form that does not occur in the actual raw libtest output. For the paragraph selector the pinned signature fragments are "assertion left == right failed", "left:0" and "right:1" at REQUEST-CORRECTED.json:66-67, while the authenticated stream reads "assertion `left == right` failed", "  left: 0" and " right: 1" at OLD-BODY1.stderr:6-8. The backticks and the space after each colon make every pinned fragment absent from the combined text. For the run selector the pinned prior observations "Source/false inserted4 bold2", "Source/true inserted2 bold4", "Publication/false inserted4 bold2" and "Publication/true inserted3 bold2" at REQUEST-CORRECTED.json:73-79 do not occur in the actual lines "F395_RETAINED_ORDER role=Source paragraph_mark=false ... inserted=4 bold=2" and siblings at OLD-BODY2.stderr:3-6, and the pinned signature "left:false" and "right:true" likewise do not match the actual "  left: false" and " right: true" at OLD-BODY2.stderr:10-11. A real OLD body reproducing exactly the authenticated historical diagnostic therefore fails admission at the observation or signature step, `run_old_stage` records a semantic refusal frontier at CONTROLLER.py:794-800, the OLD stage can never qualify, the FIXED phase is never entered and main always exits 1. The 29 mock cases could not catch this because the fixtures build frontiers that match the mock stream format (TESTS.py:239-259 with red_stdout at TESTS.py:67-85) rather than the real request fragments, so the frozen pair controller plus request is internally inconsistent in a way its own test suite cannot see. The failure direction is fail closed, so no false qualification is possible, but the qualification machinery the request exists to run cannot ever admit the RED it was built to admit.
- Recommendation: retranscribe every frontier prior observation and assertion signature fragment verbatim from the actual raw stream text (for example "assertion `left == right` failed", "  left: 0", "F395_RETAINED_ORDER role=Source paragraph_mark=false") in a revised request identity, and add a fixture that feeds the request's real frontier fragments through admit_red so the pair is proven self consistent before INT admission. This is an author pass with a new request identity, not a fix inside this review.

## 4. Findings, smells

Explicit 0. No smell finding is supported in the frozen controller or tests. The adopted Q1080 and Q1081 coverage gaps are closed by discriminating fixtures, and every plausible wrong implementation shape named in the task (wrong selector RED, panic outside the bound line, wrong assertion at the bound line, missing observations, generic unwrap inside the exact selector, exit zero drift during a body, corrupted packet image blocking restoration, reused attempt directory) has a dedicated refusing case with retained isolated fixtures.

## 5. Findings, nitpicks

### N1. The generic panic scan is duplicated verbatim inside admit_red

- Citations: CONTROLLER.py:557-562 and CONTROLLER.py:581-586
- Consequence: two byte identical loops over GENERIC_PANIC_MARKERS with identical refusal text run inside the same function. A reader must consider why the same check appears twice, and an edit to one copy in a later pass can silently diverge from the other.
- Recommendation: keep a single scan before the observation check in the next author pass. Behaviour is unchanged either way, since both copies fire on the same input.

### N2. The compile error refusal branch of admit_red has no fixture

- Citations: CONTROLLER.py:537-538, TESTS.py:343-787
- Consequence: a regression that removes the "error[" and startswith("error:") refusal would still pass all 29 mock cases, because no scripted body combines exit 101 with compile error text and the exact selector. Downstream checks would currently still refuse such a body for a missing failures block, so no false admission exists today, but the guard itself is untested.
- Recommendation: one fixture with exit 101, compile error text on stderr and the exact selector in the failures block, asserting refusal with the compile error reason, in the next author pass.

### N3. The parsed build artifact profile field is always empty for actual Cargo JSON

- Citations: CONTROLLER.py:489, HISTORICAL-CARGO-ARTIFACT-SAMPLE.json:24-30
- Consequence: the authenticated actual Cargo JSON profile object carries opt_level, debuginfo, debug_assertions, overflow_checks and test but no name key, so receipt profile is permanently the empty string. The descriptor remains a faithful text parse and nothing consumes the field, but a reader of a future real receipt sees an empty provenance field with no explanation.
- Recommendation: either drop the profile field or record the whole profile object as text in the next author pass. No target operation is involved.

## 6. Runtime, admission and scope debt, preserved

1. The controller is UNRUN against the real worker. No real OLD2 or FIXED8 execution exists. The 29 passing mock cases are evidence to consume and nothing more.
2. Real OLD2 and FIXED8 execution, independent INT execution admission, the new concrete grant, scoped verification, integration and full-feature and final acceptance are all pending debt and remain outside this review. No new Rust grant exists.
3. The historical OLD-BODY streams and Cargo artifact sample remain UNQUALIFIED. They supplied format and assertion frontiers for static checking only and carry no RED or build credit.
4. The interrupted author boundary stands. No author END is claimed here and none is fabricated.
5. The deliberately incomplete broader F-X395 product scope was not treated as a finding.

## 7. Report only gate

This pass is report only. No controller, test, request, handover, progress, plan, manifest or status file was created, edited, formatted or reverted by this review, and no remediation was performed inside this pass. All findings carry physical citations into the frozen copies, whose originals are recorded in ROOT-PROVENANCE.json. INT adopts all supported findings, GLM implements repairs separately, and independent passes repeat to zero defects, zero smells and zero nitpicks.

Report ends. Findings total 4 (1 defect D1, 0 smells, 3 nitpicks N1 to N3). Empty categories are explicit: smells 0. No owned active command exists and no owned command was ever launched by this review.
