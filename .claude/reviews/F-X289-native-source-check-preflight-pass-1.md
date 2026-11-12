# F-X289, Native source and CHECK request, pass 1

**Reviewed**: Cell-authored frozen field.rs-only increment,719 insertions, seven new controls and six existing-public-API predecessor bodies. Worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x289-codex`, branch work/f-x289-codex, HEAD and immutable Baseaad6114b42c3439e940a31ddca29f82800eeb37f.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. This is source/CHECK preflight, not a final whole-feature microscope. No compiler, product/parser import, operation, prototype, runtime, oracle or qualification executed by this reviewer.

## Defects

### D289-I1, valid modeled complex-script theme cache is excluded from the selected support domain

`crates/rdocx/src/field.rs:9578`, `crates/rdocx/src/field.rs:9593`, `crates/rdocx-oxml/src/run_properties.rs:1037`, `.claude/plans/F-X289-design.md:396`.

The new rFonts whitelist accepts the ASCII, high-ANSI and East Asian theme attributes but omits the actual existing modeled Word attribute `w:cstheme`. That attribute is explicitly read into font_cs_theme by the ordinary run-properties parser and written back by the same model. It is not an unknown or foreign raw slot.

An otherwise admitted direct explicit-o simple TOC with ordinary cached text and `<w:rPr><w:rFonts w:cstheme="minorBidi"/></w:rPr>` therefore returns negative admission and retains its old simple cache, rather than receiving the approved valid-rFonts support. The contract permits empty valid rFonts and forbids eligibility keyed to font names. No narrower exclusion of this fourth modeled theme slot was selected.

Close this actual attribute branch using the existing finite theme-value grammar, with a positive complex-script theme discriminator beside the unknown/foreign negative. Do not silently redefine the domain to only the three already listed theme slots. This is a source-path counterexample, not an executed input, and does not claim the four retained sources themselves contain cstheme or failed at runtime.

### D289-I2, late bookmark-failure control accepts an earlier failure as its promised cause

`crates/rdocx/src/field.rs:24049`, `crates/rdocx/src/field.rs:24060`, `crates/rdocx/src/field.rs:10762`, `.claude/plans/F-X289-design.md:446`.

The new positive late-bookmark control asserts only `rebuild_toc().is_err()`. It then checks receiver/model/package atomicity. Those checks are useful but cannot establish that the error was the promised late duplicate-bookmark refusal. An earlier error in the new fragment conversion, namespace envelope or prepared reopen would also pass this test and preserve the same receiver. The old pipeline's concrete duplicate-name cause is `table of contents source has ambiguous duplicate bookmarks` at10764.

Require the actual expected bookmark error/cause, preferably tied to a real existing complex-pipeline counterpart or explicit source-supported cause, while retaining every current atomicity assertion and the successful setup. An arbitrary early error must not earn A10 late/first-cause credit. The six predecessor bodies are currently unexecuted, so no actual RED is reclassified by this finding. This is a test discrimination defect, not evidence that the production implementation currently returns an earlier error.

## Exact inputs and custody authenticated

- Full approved plan887d557250a5b191d949b1720794edc48636b5221a9ebd68a60300604ad2bbe4 was read, including the finite support amendment, original45-source replacement and21 independent obligations. Actual contract reviews1/2 and their retained findings/adoption boundaries were read. No new independent credit is assigned to inherited contract reviews.
- Packet MANIFESTc62253fdc4de231b07004d92808f819cf5b457c86ac3ef1eaf310c680a8d1734 authenticates all26 members. Active field.rse101daad2d8393d7ff12d165fde4f9bf9782414110a18f3a54d6ec9038adb7aa equals the retained file. TRACKED_INPUTS.jsond4eb4a31e5fa279bed1a1cfe928cb6b9a8acded9d300e26ac62e633afa138052 accounts for all4626 exact tracked regular files and exact current membership.
- Removing only the declared branch/helper/tests recovers exact before-field.rs3561a61716d261d6bcd6e03f1e63dd8f7b769ecd63a25175a097df254c68f3c4. The sole Git diff path is field.rs. Six public-existing-API bodies and their helpers are byte-identical in predecessor-ready-field.rs. The private grammar unit is excluded from predecessor credit and no missing-symbol or compilation failure is called semantic RED.
- All instruction/plan/review/proposal/policy pins authenticate. Both retained standalone formatter receipts have actual exit0. They supply formatting evidence only, not type/runtime success. All four original selected ZIP hashes authenticate with their2/2/3/2 required entry counts, including literal cell10 only in merge0/styled1. Raw source authentication supplies no new operation/native/font qualification.

## Source assessment without additional findings

**Mandatory scans and error partition**: original clone_for_staging, prepare_staged_package, complete complex Toc scan and complete simple diagnostic scan retain their original order at field.rs3389 through3398. New admission runs only after those succeed, with no complex spans and exactly one accepted simple diagnostic. Mixed/multiple owners retain the original code. New direct-source grammar rejects unknown child/property/attribute, expanded duplicates, extra pPr/spacing, wrapper/related/table/control and text/comment/PI gaps before CT_P fragment construction. Unsupported cases are not discovered by speculative downstream errors or a catch-all error-to-None. The mandatory later malformed-complex scan remains before the new branch.

**Ownership, namespace and numeric admission**: qualified ancestor identity restricts the owner to a paragraph directly in the actual main body. Child-order/multiplicity bits and exact field-end adjacency retain outside whitespace rather than deleting it. Spacing/run measurements follow the existing decimal syntax and exact pre-rounding target ranges. Word names, expanded attribute duplicates, XML namespace and declaration decisions are explicit. The rFonts exception is D289-I1. Instruction admission requires explicit valid o and at most one argument-free h/z, retaining exact decoded instruction for escaped instrText. Argument-free/other selector/INDEX/TOA cases keep their old path. Actual font names, cache text, case names and source hashes are not gates.

**Conversion and final publication**: only the positively selected fldSimple envelope/cache is replaced. Conversion locally qualifies generated runs, carries valid dirty/false-lock semantics and does not replace paragraph opening/pPr/root namespace scope or neighbors. The actual paragraph reader and whole converted document validation remain fallible after positive admission. Prepared reopening consumes the modified independent package, then recursion sees the complex owner and reuses existing source discovery, style/layout/omission/bookmark/PAGEREF/final-validation logic. The receiver commits only after that full recursive success. No empty intermediate receiver, permanent boundary paragraph, new source authority, cache, module, public API or generic generated-table eligibility is introduced. The complete original text inverse confirms old complex bodies and consumers remain unchanged.

**Controls and scope**: seven source-defined tests cover absent/empty/spacing shells with zero/one/many headings, exact adjacency versus newline, unsupported duplicates/properties/instructions/locks/cache/wrappers/multiple owners, q alias/foreign-w scope, mandatory later scan error and atomic late refusal. D289-I2 identifies the missing cause discrimination in the last control. No actual listing, successful producer, operation/held-state result, entry count or current-source RED/GREEN is claimed. The existing scalar grammar unit is new-helper testing, not predecessor semantic evidence. Exact original-four current Native/Python/CLI operation/target/output controls remain pending and cannot be replaced by the smaller local fixtures.

**Structure and preservation**: zero additional findings in source ownership, schema sequence of generated begin/instrText/separate/end runs, unsupported old continuation or error publication boundaries. No new trait/module/file/API/state family is introduced in the implementation. No allocation, timing, Source callback, physical font or right-edge claim is inferred from the source scan or generated bookmarks.

## CHECK transport and pending gates

The actual packet contains a requested `cargo check -p rdocx --all-targets` command and explicitly says not to run a controller automatically. It contains no executable CHECK controller. This review therefore supplies source/request preflight only. Root's future wrapper must independently bind actual source, effective tools/config/profile, raw child exit and guards. No nonexistent controller is approved or reported executed.

Shared HLD03/04/08/10/12/14 and public Native/installed Python/CLI carriers are explicitly held and remain required before the final implementation freeze. Their absence at this bounded initial checkpoint is not presented as a completed feature. Source fixes, scoped check/producer/membership and genuine existing-API old semantic outcomes still need separately authorized phases after review.

Original four2/2/3/2 operations, selected45 plus independent21, historical50 non-equivalence disclosure, unchanged0.5pt bounds, physical occurrence/font/native Word/SDK3.0.1 all-errors, public held/fresh/typing/WASM/package/hash49/pixel7 and full final union remain pending. No input substitution, denominator change, scope waiver or new user decision follows.

Review pass ends with this file. No author remediation occurred in the audit.
