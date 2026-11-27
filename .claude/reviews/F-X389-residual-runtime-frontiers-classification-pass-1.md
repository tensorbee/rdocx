# F-X389 residual runtime frontiers classification, pass 1

Independent reviewer: Codex agent `/root/f378_none_origin_review`, 2026-11-27. The reviewer authored neither the new tests nor the relevant production owners. Findings: 3 supported test defects, 0 supported product defects, 0 smells and 0 nitpicks. Proposed finding ids Q1129/Q1130/Q1131 require INT registration. This classification does not remediate code or replace failed runtime epochs with source-level success.

## Actual evidence authentication

Worker W is `../rdocx-s961-f-x389-codex/`. R means W`.claude/scratch/F-X389-residual5-and-currentGOOD-run13-20261127/`. Current comparison source is SHA256 `cf538905a14e85b6c8a761665446a9c787da3ac3cc91178f21ac8bfd18e3eac4`, revision source is `57bb9faaba800f79ce4d95b142545b693caac15b447c949747cd5beb2fee4bf2` and worker plan is `fbe5aa6640d8fa444aeba2c0b6aaa4c254147d87bd114402b8fdd070bc97a047`.

At initial inspection HANDOVER/manifest were not yet present. I authenticated available direct actual receipts/raw first, without calling that state sealed. During this pass the completed packet appeared. Read its HANDOVER and independently authenticated all159 listed members against manifest SHA256 `95da25183f7441f7890e0beebcb8d185477c005ef6854982b507bb4c0931b46d`.

Independently checked all21 started/waited receipts against RESULTS, all42 stdout/stderr byte counts and hashes, actual current35 guarded files, global PRE/POST and each command's PRE/POST guards. The Cargo artifact descriptor and recorded artifact metadata remain their actual supplied identities. I did not inspect or execute the binary.

Actual run95208 ended1. LIB and10 exact catalogues passed0. Seven independent bodies passed. BODY3, BODY4 and BODY5 returned101. See R`RESULTS.json:3` and each corresponding `BODY*.RECEIPT.json:11` through13. Independent bodies continued after semantic failures under the actual granted protocol. None of these three failed bodies is passed by this review.

## D1, proposed Q-S961-INT-1129, shared-comment control guesses the wrong first error

Citation: W`crates/rdocx/src/comparison.rs:48130`.

The marker body tests same-name, same-id, same-comment, unchanged-earlier and disjoint-positive in that order. Its common nonpositive assertion hardcodes a paragraph-boundary error, selecting owner1 for same-comment. Actual same-comment instead returns `comparison acceptance does not reproduce the edited stories at body story item[1]`. That real first Result is printed at R`BODY3.stderr:1225` and compared against the wrong expected value at `:1227`. BODY3 actually waited/returned101 at R`BODY3.RECEIPT.json:11`.

The approved A7/A8 and T7 require preserved duplicate prevention/refusal, first Result and atomicity. They do not prescribe that every shared marker shape reaches the same paragraph-boundary guard. The source retains the terminal exception's cross-owner identity exclusion at W`crates/rdocx/src/comparison.rs:25592`. It also retains the later candidate acceptance check at `:1714`, which returns the observed acceptance-body error before successful publication. The actual late error does not establish which earlier internal branch or prepared identity representation was selected. No new internal producer trace is invented here.

This is a test first-error expectation defect, not evidence that a shared-comment input was admitted or that a guard must move. Preserve the normally constructed complete comment graph and require its actual existing authoritative first Result. Keep same-name/same-id expectations separate rather than replacing all marker outcomes with one generic Err. Do not change product ordering merely to obtain the guessed message. The shared-comment refusal alone does not isolate the cross-owner identity guard from the independent postcondition guard, so its mutation coverage must retain that limit.

Actual reached coverage: same-name and same-id both returned their expected paragraph0 errors and completed their post-error original/edited bytes and revision-snapshot assertions. Their actual printed Results are at R`BODY3.stderr:237` and `:562`. Same-comment completed normal input load/save and returned the actual Err, but its wrong error assertion aborted before original/edited bytes or revision snapshots at comparison`:48136` through`:48140`. Those same-comment atomicity predicates remain unvisited. Unchanged-earlier, disjoint-positive, their resolutions/recomparisons and final visited5 assertion remain unvisited. No full five-case pass follows two earlier completed cases.

## D2, proposed Q-S961-INT-1130, complex-field setup mistakes plain text for an outside owner

Citation: W`crates/rdocx/src/comparison.rs:48186`.

The new test asserts FieldBalance::Uncarried for both actual original and edited first paragraphs. Its original construction at `:48147` contains a balanced complex NUMPAGES field followed by ordinary plain text. The edited partner has a hyperlink after that field. The first setup assertion fails on the original, before compare. Actual R`BODY4.stderr:106` reports the assertion and its source line, with waited101 at R`BODY4.RECEIPT.json:11`.

The existing helper does not classify every plain run as an Owner. `paragraph_field_events` at W`crates/rdocx/src/revision.rs:2105` emits Owner only for a modeled qualified direct fldSimple or hyperlink. Begin/End come from the actual complex markers. `field_balance` at W`crates/rdocx/src/comparison.rs:26234` sets uncarried only for Owner at depth0. A complete complex field followed by ordinary text is therefore Whole under this helper. The edited hyperlink outside End supplies the actual outside Owner and is Uncarried. That distinction is existing policy, not a helper defect or permission to change it.

Recommended bounded setup correction: preserve the actual parsed Begin/End fixtures and assert the real asymmetric original Whole and edited Uncarried premises, including the actual outside hyperlink/Owner on the edited side. The scenario still contains the deciding uncarried partner. Do not fabricate markers, clear parsed Field data or alter field_balance to count ordinary text as a new owner. Preserve the already separate genuine carried positive. Any alternative fixture must prove its actual owner predicates rather than merely carry an Uncarried label.

Actual reached coverage: first competing=false pair was normally constructed and reopened. Original Begin and End presence checks completed. Its wrong balance assertion then failed. The edited balance assertion, immediate before snapshots, both comparison attempts, exact first-error assertions, atomicity checks and independent later-table-error control all remain unvisited. No first-error competition has run, and no semantic refusal of this complex case is qualified yet. A corrected setup must retain each actual later first Result instead of assuming the currently unexecuted expected strings are already proven.

## D3, proposed Q-S961-INT-1131, held snapshot equality incorrectly requires an old body fingerprint after successful comparison

Citation: W`crates/rdocx/src/comparison.rs:48263`.

The test retains an actual owned StoryRevision snapshot before comparison, successfully compares a different terminal paragraph in that same body, saves/reopens pending output and finds five generated revisions. It then compares the fresh id70 StoryRevision to the entire old snapshot. Actual R`BODY5.stderr:924` through927 differs only in the Body StoryId fingerprint: fresh9101958482540661523 versus old8337199693788128393. Id70, Prior author, timestamp, Insertion kind, visible text, part and owner index are identical. BODY5 waited/returned101 at R`BODY5.RECEIPT.json:11`.

StoryRevision derives equality over all fields, including its StoryId, at W`crates/rdocx/src/revision.rs:102`. StoryId includes a fingerprint and is documented as an owner identity for one operation at W`crates/rdocx/src/document.rs:1247`. Body owner fingerprints come from the actual body XML through `body_fingerprint` at `:14285` and `structural_fingerprint` at `:22554`. Story snapshots select their actual current physical owner at revision`:1185`. Successful comparison changes the body, so preserving an unrelated revision does not require a new snapshot to carry the original whole-body fingerprint. The public story accessor expressly corresponds to Document::stories for the same document at revision`:178`.

This is a cross-epoch snapshot-oracle defect, not proof of held revision corruption. Compare stable revision metadata and actual held content/source while validating each fresh snapshot against its own current physical story identity. Keep the actual part/kind/owner association, current StoryId validation, complete id membership, author/timestamp/kind/text and literal held-source assertions. Do not delete all story checks, compare only counts, overwrite old snapshots or preserve a stale fingerprint in product code.

The same overstrict equality appears later in this test at comparison`:48392` and `:48514`, after other successful body transformations. Reconcile this same invariant at those sites. Full equality remains appropriate for unchanged immediate-input snapshots after a refused operation and must not be weakened globally.

Actual reached coverage: original held id70/author/kind setup, public comparison success, edited byte invariance, pending save/reopen and five generated revisions completed. The first stale-fingerprint assertion aborted before generated-id uniqueness/exclusion checks, physical role lookup, partial content/mark selector calls, their counts/membership/source predicates, full author selections, unrelated held-id removal and the final changed-held refusal partner. None of those later operations or their atomicity is passed in run13.

## Disposition and limits

Recommend registering the three supported test defects under proposed Q1129/Q1130/Q1131, preserving run13 and every reached/unvisited boundary. Remediate only the actual expectations/setup/snapshot projection within the existing approved controls, freeze the exact diff and obtain affected independent review before source-bound execution. Do not use these corrections to approve a new input grammar, weaken genuine atomicity or change product errors/identity policy.

The seven actual passing bodies retain their own source-bound results. They do not turn these three groups green, provide a mutation kill, complete LOCAL or replace full microscope/scoped/HLD/integration and final sprint gates. No product fix or new runtime observation was performed by this reviewer.

Only this assigned report was written and prose-checked. No source, tests, expectation, plan, status, progress or scratch file changed. No Cargo/native/helper execution or remediation occurred. END releases the canonical report-only lease and returns disposition to INT.
