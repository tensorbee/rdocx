# F-X358, B3 lower observation source microscope, pass 1

Reviewed: the retained seven-file B3 source proposal in `.claude/scratch/F-X358-b3-lower-observation-source-20261122`, including both proposed phases, before images, directional changes, common controls and finite evidence. Fixed exact edits add 2948 lines and remove 329 across 313 replacement groups. Diagnostic adds 2943 and removes the same 329. These are private source snapshots, not an applied product diff or a formal feature-completion microscope.

Verdict: **2 defects, 0 smells, 0 nitpicks**. Both defects affect the diagnostic and fixed proposals. Do not apply or compile these snapshots as a clean source selection.

## Independence and authority

Ruby authored this source proposal. I did not author these Rust changes, controls or source evidence. I previously authored a bounded F358 map-materialization design proposal and disclose that history. This is an independent assessment of Ruby's source, not an independent reassessment of my earlier design authorship. Root owns registration, adoption, actual Tree2 state and execution.

I authenticated all 89 direct manifest members, including the 21 image identities. The handover SHA-256 is `a2aad44c1eb556d52183140d52387a1572f1621046cb4b2ae16a1a5d8351d756`. The manifest SHA-256 is `192654a25a747e672b702926eca7f857d6d1664670812bf9738b6e11701ff54f`. The branch observed was `sprint/s96.1`, with existing shared documentation modifications left untouched. This audit writes only this review.

## Defects

### D1, Q-S961-INT-631, an existing control transport caller lacks the new operand

`.claude/scratch/F-X358-b3-lower-observation-source-20261122/fixed/content_control.rs:1856` calls `work.mapped_source_record(&produced, map)` with two operands. Its actual work receiver is `&mut WordOperationWork` at `fixed/content_control.rs:1829`. The changed method at `.claude/scratch/F-X358-b3-lower-observation-source-20261122/fixed/text.rs:6121` requires the third `ruby_output` operand at line 6125.

The six Q608 extractor substitutions are exact but do not adapt this separate existing transport call. The proposed crate therefore contains an arity mismatch before any new body can execute. Preserve this caller's old output, error and unsupported-route behavior and supply its explicit absent observation, rather than inventing positive control transport support. Root independently confirmed and registered Q631 during the audit. This is source evidence, not an observed compiler diagnostic.

### D2, Q-S961-INT-632, new controls pattern-match an Arc as BodyContent

`.claude/scratch/F-X358-b3-lower-observation-source-20261122/fixed/document.rs:14296` declares `CT_Body.content` as `Vec<Arc<BodyContent>>`. The new mutable helper at `fixed/document.rs:35763` directly matches `BodyContent::Paragraph` against `&mut document.body.content[0]`, whose type is `&mut Arc<BodyContent>`. New immutable controls repeat the direct pattern against `&document.body.content[0]` at lines 35818, 35924, 36018 and 36054.

Reference match ergonomics does not convert an Arc enum owner into its contained enum for these patterns. These controls therefore have type mismatches before their genuine parser, cache or output assertions can qualify anything. Immutable inspection must reach the actual contained value. Mutable setup must use the actual ownership-checked parsed slot and retain the declared source-identity premises. A synthetic replacement model or silent clone would change the intended discriminator. Root independently confirmed and registered Q632. This is source evidence, not an observed compiler diagnostic.

## Smells

Zero additional smells found in the bounded source assessment.

## Nitpicks

Zero nitpicks found.

## Evidence checked and conclusions within scope

- Independently reproduced all 14 whole-file forward and inverse equations from EXACT-EDITS, recovering each complete before image and each proposed phase. The only diagnostic/fixed difference is the declared final owned-observation publication omission. Their common controls and all other bytes are identical.
- Independently recovered every complete old test module after removing the exact common insertion and reversing only the recorded mechanical optional-None adapters. Counts are document 407, text 395, Ruby 15, Revision 43, control 24, numbering 69 and styles 27, totaling 980. Old fixtures, assertions and expected outputs are protected by whole-module byte recovery. Fifteen new common tests remain unexecuted.
- Independently recovered all three Q608 files by exactly six extractor substitutions, one control, four numbering and one styles. This also confirms that D1 is a missed actual transport caller, rather than a discrepancy in the protected extractor evidence.
- Both virtual rosters preserve the same 5567 paths. Exactly seven metadata/image rows change. All 220 compiler-input paths remain present and only the seven declared source hashes change. Other 213 compiler inputs remain exact. These are retained and virtual receipts, not a fresh live-tree readback or fresh hashes of the other 5347 assets.
- Traced constructor-born direct registration and cached-origin selection separately. Direct facts retain the actual existing capture map Arc. Cached occurrences use the actual matched view's born Field-relative range, source Weak and current frame interval with a selected map materialization. The unchanged matcher owns its per-pass consumed bitmap. Equal XML, names or model equality supplies no ownership proof.
- Checked the six actual map buffers and shared clipping/selection policy. Their owned elements do not conceal additional Vec or String payloads requiring a nested allocator channel. New destination Vec growth is checked and fallible. The legacy slice retains its old Results, stages and allocation convention. The ordinary Arc allocation convention remains a stated limit.
- Traced real Ruby start/base/end calls, current-last-frame binding at actual nonempty sink writes, nested stack handling, parent temporary-sink exclusion, old-error frame handling, and final extraction. Actual sink/copy work completes before metadata publication. Root ownership stays outside the five observed old Result closures, through restoration, late composition and final old admission. Batches retain Root weakly.
- Checked the three extractor handoffs and explicit required-None backstops, whole-buffer lease ownership and explicit copy Result completion, checked contiguous copy projection, selected-row duplication and semantic retirement. Assembly captures its actual Raw recipe before dropping borrowed pieces. Parent Cow/map storage remains owned through actual return scopes. This is source reasoning, not a measured allocation or lifetime result.
- Checked the five observed Source initializers and four observed late-w14 calls. Body-item has no late planner. Actual None preserves the same Source and batch. Actual Some performs old composition once and only after old success reports the required unsupported correspondence. Ordinary notes retains no observation. General completed-Source reuse remains unqualified.
- Checked Revision's inherited Root and actual paragraph output slot, its old emit/map/reparse/identity-adoption/receiver-assignment ordering and its explicit unqualified post-reparse handoff. Q626 removes the unused recipe operand. Q627 restores the original wrapper seventh content-map operand and leaves its unqualified observation path absent. No new public carrier, trait, generic framework or module is justified or added by this proposal.
- Read the actual first-premise controls for direct and nested output, dirty imported Field/cache edits versus property-only raw replay, distinct temporary buffers, real late Some/None branches, related readers, shared map selection, capacity arithmetic and later old admission error. Their premises and outcomes are not executed evidence. Exact straddling-gap and within-transformation output-domain-switch refusal witnesses remain explicitly unproved.

## Remaining qualification

No Cargo, strict check, test discovery, test body, saved executable, live Tree2 image, target, Native source, remote action or controller was invoked or inspected. The retained rustfmt syntax receipts provide no type credit and do not discharge D1 or D2. No passing RED/GREEN or first-premise result is inferred. Actual Tree2 remains under Root's Source160 authority.

After separate remediation and a different source assessment, compilation and genuine control execution remain necessary. B3 eligibility, unsupported clone/namespace/reparse/byte-only joins, full Native pre-install delivery, provider/funding, full-feature completion, formal status and final sprint gates remain open. No additional correctness, contract, panic, OOXML-preservation or structure finding was established in this bounded pass beyond D1 and D2.

Source review END. Return control to Root without remediation.
