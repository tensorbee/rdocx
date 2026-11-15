# F-X363, design contract, pass 1

**Reviewer**: Codex /root/contract_337, nonauthor of the F363/F364 plans, private production prototypes and assertion campaign.
**Reviewed**: current canonical F363 draft SHA2569182ba2e81e73eec98845546655406ff05327f11ac46b1c861c9eba88fa2ff05,174lines. INT confirmed87a07272 identifies its containing commit, not the file hash. The approved F364 provider plan is c321b8e6af79b2b7c810f9e5603d4cb9d00ff3301e2bb2d56f6b49292c61591d. Actual F364 LOCAL completion is still pending.
**Verdict**: 0 defects, 1 smell, 0 nitpicks.

Mode is independent design-contract audit. Only this report is written. No source, test, plan, status, Cargo, preparation, commit, target, temporary script, binary or evidence file is changed. No held worktree or F340 worker is read. Return to INT after this report, with no remediation inside the audit.

## Defects

None. 0 defects.

## Smells

### S1, A5's exact original callback location is not discriminated by the retained public assertions

`.claude/plans/F-X363-design.md:88` requires exact original callback owner/part/path/order. Its evidence summary at `.claude/plans/F-X363-design.md:170` records original callback observations. The Native formatter contract requires the original paragraph location at `docs/hld/10-bindings-spec.md:2943`.

The actual final composed assertion body at `/Users/atulsharma/rdocx-temp-custody-20261112/s961-f364-design-1/checkpoint-20261114/design-and-evidence/mutants/fixed-document.rs:108805` checks StoryKind::TableCell, part name, JSON path item.name and occurrence. The related-row assertion at the same file:108910 checks the same axes. Neither compares the returned ContentLocation with a qualified location captured from the original input, nor asserts its owner_index, item_kind, index_path or end state. ContentLocation includes those independent axes at `crates/rdocx/src/document.rs:1305`, and StoryId includes the owner index and fingerprint at `crates/rdocx/src/document.rs:1249`. JSON path is not the paragraph's index_path.

Thus a formatter receiving the correct part and kind but a location from a different original cell, or from the expanded output rather than the original row, can satisfy the present public assertions. Scoped/unscoped inventory comparison checks two producer results against each other, not callback identity against an independent original location. Existing unmarked F284 paired-callback equality and the plain body-numbering location control do not establish this marked table/row case. The two final F363 public assertion bodies are byte-identical to the retained F363 owned tests, so the later F364 composition does not add this check.

Retain all72 successful private public cases at their actual asserted boundary. Add a bounded full-location assertion to the existing body-table and related-row formatter fixtures, selecting the actual qualified original paragraph location before rendering from the known fixture owner. Compare both callback locations with that original ContentLocation, including a fixture whose original cell index differs from the expanded output's index. Preserve all existing counts, values, path, occurrence, namespace and save/reopen checks. Keep the canonical gate pending and reconcile the evidence wording until this exact A5 observation is available. This is an existing F363A5 coverage gap, not a newly demonstrated production bug or a new product invariant.

## Nitpicks

None. 0 nitpicks.

## Authenticated source and custody

Read story custody handovers before reviewing the draft, the approved F364 contract, workflow/design/generated adapter guidance and applicable namespace/Source/template HLD clauses. The F363 custody manifest ad16e11204e5c531b3f71a874b3ec61d648bce2a3161bce6fdeb7965400ec3d1 authenticates all153entries. The F364 manifest0db23530bae34ab4261b18192782dd48fa3164ddef54b6dee3f59dd134922fa6 authenticates all138entries. Independently streamed every listed file hash, with zero mismatches.

All11retained original scanner/callee functions and the complete48free-reader closure still match current canonical text and their recorded body hashes. The current template_direct_table_children body is20cb384f0f45b14eafe03575dd6cae0036eab3eb6c9395f7ce415b487fe48c18. The declaration/displacement visibility and final-newline convention was accounted for rather than comparing incompatible slices.

The F363 production patch a365234b changes only the displacement calculation and physical before/after values in the existing table-child producer. Independently reconstructed all four mutation sources in memory from the retained fixed helper and matched the complete saved source images and hashes. Their observed101 failures are genuine compiled semantic failures, not missing APIs or compile errors.

## Contract and consumer inspection

The coordinate algorithm is concrete. Compute0or3for the exact supplied input once, translate before before using it as table key/frame start/whole-input scan base, and translate after for Empty/direct-child boundaries. Interior FEFF and multibyte text remain byte positions. A leading signature is neither removed nor reinserted. The direct matrix locates literal table/row/opaque/empty spans in original bytes, rather than comparing two shifted readers.

Current canonical template_direct_table_children at document.rs:19281 joins into prepare_template_source_programs_in at19496. Its keys and child starts reach the existing physical story/namespace inventory. The relative story_element_end reader at14789 still receives an actual tag slice and adds its supplied physical base once. Qualified modeled-story admission, foreign opacity, tblPr/tblGrid exclusion, row flags and direct-child ordering are unchanged. Structural empty/foreign fixtures are explicitly not new public schema admission.

The scoped preparation and refusal fixtures exercise actual parent Source, scoped/unscoped bytes/scopes/locations, foreign operation rejection and reached-Field sticky paid-copy exhaustion. Their private F362 inventory carrier and lower changes remain unapproved composition, not new canonical APIs or authority. The actual canonical callable source_document, prepare_template_field_from_read and repeat_source operations exist. No new Source ingress, quota, trait, generic, module, public signature or validator is needed for this three-line repair.

F364's whole/child/frame/part coordinate correction remains a separate approved provider, with actual completion required before F363 claim. F363's public/source gate on that actual integrated ancestor remains mandatory before F362 claim. Neither private bridge nor whole composed Native file may replace canonical source. Current public normalization successes are positive controls, not manufactured public RED. No dependency cycle or prototype-based completion permission was found.

## Actual independent immutable-artifact replays

Ran only retained binaries with stdout/stderr captured in memory and no files or target writes. Each binary's SHA256 was identical before and after execution. RUST_MIN_STACK8388608 was set. These are semantic replays, not fresh Cargo, canonical Native or native-application qualification.

| Artifact and selected assertion | Actual result |
| --- | --- |
| F363 base-full-unit ecb4f6bf27fb4b9a19b4dd6277fcb4872eea695ef6c47648fb8c8eab9c2cf235, document::fx363_template_table_children_have_physical_source_coordinates |101,0passed/1failed. Physical outer132/inner311 differs from logical129/308. Empty and nonempty source ranges are independently asserted. |
| F363 restored-unit6230085647bba4a1972c3526be7b700d2cb5d4c189cbed222e5a03aa12b89c8e, same exact assertion |0,1passed, including10matrix cases. |
| F363 omit-after-unit24752a22e8be5a36aff6d5b5642dd2b9001dc6e3af9d993a8f2baae66ebbac62, same exact assertion |101,0passed/1failed. Empty row163..168 versus163..171 and empty foreign171..197 versus171..200 independently kill the omitted-after correction. |
| F364 composed restored-unit291a81fa82fd3e38ef11fb96c6c2fa8b9f782e8c820eb379e2f8df4d878fba84, fx363_ group |0,5passed. Direct, scoped/unscoped, all48body,24related and atomic source/callback/marker groups pass at their asserted boundary. |

Initial own exact filters used document::tests:: instead of the artifact's actual document:: prefix. Each selected0tests and exited0, receiving no evidence credit. Corrected exact filters above selected one test each. The successful five-test composed group already used the real filter and needs no relabeling.

The original F363-only24plain/6marked-success/18marked-refusal body observations and excluded known downstream observer remain historical evidence of F364. The final F364 composition removes the valid-input-refusal observer, and the complete public assertion groups have no such exclusion. The first nonadmitted related fixture attempts remain failures, replaced by the admitted row-loop fixture. No aggregate first-pass GREEN is manufactured.

## Gates and remaining closure

Inherited formatting1 and strictClippy101 are honestly recorded. The paired diagnostics contain the same21frozen lower errors and stop before Native qualification. Owned helper/tests formatting, all-target check and adapter evidence cannot replace actual current-canonical strict gates. Existing78template and64namespace/comment observations retain their source boundaries, with no new broad execution by this review. Prior49hash applicability is not a fresh harness result and no baseline is changed.

Correctness, coordinate bounds, fragment/whole-input domain, owner grammar, namespace/opaque preservation, Source/refusal policy, API/dependency closure, mutation semantics and final-gate separation produced no additional finding. No outside product fault was established. The remaining S1 concerns the exact callback-location discriminator. This pass does not approve the plan on INT's behalf. Actual canonical worker RED/GREEN, HLD implementation, scoped strict gates, independent microscope and final Source/binding/schema/native/Word/hash/CI/three-host/full-sprint qualification remain mandatory.
