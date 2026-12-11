# F-X289 simple-heading TOC support contract review, pass 2

Independent reviewer: s96_parallel_readiness. Successor proposal author: Root. Review pass1 ended before this author remediation.

Verdict: 0 defects, 0 smells, 0 nits in the affected source-contract successor. D289-S1 and D289-S2 are closed at proposal level. No implementation, runtime, native qualification or feature approval is supplied. Root has not adopted the new production scope.

## Frozen inputs and actual inspection

Read the complete successor2 REPORT.md, SHA `f9c82366d0234f6917f3609c3ff927a54cf6c52c165275bca1cce25fcef60aeb`, complete D1_D2_ONLY.patch and SOURCE_PINS.json under `/private/tmp/s961-f289-simple-heading-toc-support-proposal-2`. Manifest SHA `91a156e5c03f125990792fe494cc2fbc5c8ff43fccd2dacd1d696d419e8c0354` and all three members match. All11 current source/spec/plan pins, both policy input receipts and all four exact ZIP/member maps match. The full current approved F289 plan and progress remain evidence-only and source-bound.

Read the actual existing preflight, paragraph-boundary scanner, fragment scanner, entry edit/reuse, generated simple conversion and caller paths. A stdlib read-only ZIP/XML inspection confirmed the unchanged four physical subjects. No product parser/import, generator, build, test, Word action, operation, render or measurement ran. No file outside this private review was written during this review pass.

## D289-S1 closed: adjacency now supplies the missing helper precondition

Proposal REPORT.md:42 requires the simple start to equal the actual paragraph content_start, not merely follow it after whitespace. It also requires the simple end immediately before the paragraph close. REPORT.md:48 and :64 put that finite shell decision before speculative fallible conversion helpers. REPORT.md:112 requires an adjacent positive beside an identical newline-prefix retained control.

The actual boundary scanner sets content_start immediately after an empty pPr at `crates/rdocx/src/field.rs:11825`, or after a nonempty pPr close at :11841. It does not consume following whitespace. The actual reuse test at :12172 requires content_start == begin_run_start. The successor converts only the exactly adjacent owner to a begin/instruction/separate/end sequence with no result cache, so the new begin starts at that same physical offset. The source must remain a single paragraph, begin_content.has_run is false and the bounded pPr does not set blocks_replacement. Those are the actual alternative conditions in :12173 to :12174. End adjacency makes after_end empty for the additional :12190 refusal condition. This closes the source-derived precondition rather than deleting outside-owned bytes.

The narrowed domain deliberately retains the old behavior for a newline, comment, PI or other pre-field gap. It adds no permanent boundary paragraph and makes no claim that an old whitespace-prefix input already rebuilt. The final generated0/1/many topology, field balance and repeat rebuild still need actual implementation controls.

## D289-S2 closed: a finite shell decision precedes the fallible fragment scan

Proposal REPORT.md:42 now permits only absent/empty pPr or a pPr containing one empty qualified Word spacing property with valid bounded attributes and declarations. Duplicate pPr, duplicate spacing, any pStyle/tabs/other property, unknown attributes and unproved declarations decline this NEW extension. REPORT.md:48 explicitly requires that negative eligibility decision before toc_fragment_scan, generated_simple_span or downstream helpers. It does not introduce a catch-all Err-to-None. REPORT.md:114 names the duplicate, unsupported-property, namespace/value and old mandatory-error discriminators.

This restricted shape corresponds to the actual helper branches:

- `crates/rdocx/src/field.rs:12397` recognizes the pPr root. The duplicate-root error at :12398 cannot be reached by absent/one-root admission.
- The child key set at :12526 permits one spacing child. Its duplicate-property error at :12527 cannot be reached after the stated multiplicity proof.
- The special replacement blockers sectPr/numPr/pPrChange at :12532 are outside the new grammar. Spacing may mark has_opaque_properties at :12524 but does not thereby set blocks_replacement.
- The missing/duplicate style-value error paths at :12537 to :12567 require pStyle, which the successor declines before this helper.
- Attribute/declaration decoding must already be positively proved by the new shell scan. Actual unexpected downstream XML, namespace or conversion errors still propagate after positive admission. The contract does not infer those proofs from a lossy typed projection.

Original operation ordering remains `clone_for_staging`, `prepare_staged_package`, original Toc scan and original simple diagnostic scan at field.rs:3389 to :3397. The existing simple-only return at :3398 explains why an extra out-of-domain eligibility error would have changed behavior. The successor preserves that old result for declined shapes and keeps every error from the original mandatory scans in its original order. A late original mandatory error is not suppressed by an earlier unsupported owner. This is a closed design obligation, not evidence that an unimplemented scanner has passed it.

## Actual exact-four correspondence

All four source XMLs have one direct main-body paragraph with adjacent pPr/fldSimple/end spelling. Each pPr has no attributes and exactly one empty qualified spacing element:

```xml
<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>
```

Each fldSimple has only qualified instr=`TOC \o "1-3" \h \z`. Its ordinary cached run contains rPr with one empty rFonts specifying Liberation Sans in ascii/hAnsi/eastAsia/cs, one empty sz val22, and t with xml:space=preserve. No source was regenerated or serialized by this inspection. These real bytes fit the narrower positive grammar, rather than an easier substituted fixture. The shell is not keyed to the exact font, spacing values, STORED text, source ID or hash.

The selected hashes and entry expectations remain:

| Exact source | SHA256 | Required entries |
|---|---|---|
|273-toc-merge0-styled0|ec775d442030db385f2b028b22781a45b5feeaa9f92964da26b16f56f86421d6|2|
|273-toc-merge1-styled0|85c1e1a046d66f176d9b0e4895fdfbbd76aa0808b520c4218eb58c7358056887|2|
|273-toc-merge0-styled1|1e8a6891de3796c2e82651b1b0de4d5fee1f06b9da013b7526dfd71b3eed4f1a|3|
|273-toc-merge1-styled1|c4144afc2f2e5fdc73125c6e882b30ffda10635b8e86be4b56523464524273fe|2|

Only merge0/styled1 includes literal cell 10. Inspecting its physical source does not prove its final omission/page/target behavior or any native pass.

## Other affected boundaries

| Aspect | Assessment |
|---|---|
| Ownership and cache | 0 findings. REPORT.md:44 to :46 and :66 to :70 limit destructive conversion to the positively proved ordinary cache in that actual direct owner. Raw neighbors, complex/mixed/wrapped owners and opaque content retain old semantics. Entry formatting remains the existing pipeline's responsibility. Retaining pPr through conversion is not a claim that its final generated style/tab overlay stays byte-identical. |
| Namespace envelope | 0 findings. REPORT.md:66 requires local Word declarations, exact decoded/escaped instruction and no root declaration replacement. Existing generated conversion at field.rs:28044 to :28068 is the concrete local-run precedent. Existing fragment/boundary scopes at :12348 and the actual entry edit remain mandatory. q aliases, foreign w shadow and local declarations require implementation tests, not a source-only pass. |
| Instruction and original retention | 0 findings. Explicit-o plus optional h/z stays distinct from the old standalone argument-free TOC and mixed complex controls at regression_test.rs:12443 and :12487. Existing generated_table_opcode at field.rs:26065 has the broader policy != Toc condition, so REPORT.md:64 explicitly forbids inheriting INDEX/TOA support when exposing the new private simple mode. |
| Errors and publication | 0 findings. REPORT.md:48 to :50 and :70 preserve atomic downstream failures after positive admission and receiver independence. The actual Native candidate is committed only on full success. Python retains its actual Conservative policy at binding document.rs:16963. The CLI remains the existing commands.rs:2098 callable. Successful CLI save is compared to an independent no-action publication of the same raw input/target stage, not excused by a whitelist. |
| Public surface and source identity | 0 findings. Existing Native/Python/CLI operations and report schema remain unchanged. No caller-side conversion, new TOC, public API, WASM exposure or fixture replacement is proposed. The input passed to each operation remains the same exact selected ZIP. |
| Native and final qualification | 0 findings in the retained contract. REPORT.md:86 to :105 preserves actual source/bookmark/target/page/label/save-reopen-repeat proof, original-input Word actions, SDK3.0.1 all-errors, physical fonts/occurrences, selected45 and independent21 criteria. Old0-entry failures remain failures. The proposed support does not qualify them by itself. |

## Handback

The two prior IDs are closed only for the successor's design contract. No new defect, smell or nit is found in this affected review. Runtime entry counts, source/Field/resource behavior, zero/one/many composition, held/fresh state and exact final oracles remain pending. No confirmation run or product edit was performed.

Root still must explicitly adopt the precise production scope and definitive HLD/owner contract before implementation. Current approved F289 is qualification-only at plan:38 to :40 and :135 to :140. Proposal REPORT.md:105 to :107 preserves that distinction. Nothing here reopens F273/F278 completion, changes Q-S961-04, substitutes any of the four selected inputs or supplies final acceptance. This review pass ends with this file.
