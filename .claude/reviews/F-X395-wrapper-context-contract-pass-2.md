# F-X395, wrapper context contract, pass 2

**Reviewed**: The complete Q940 pending amendment at sole plan lines364-410, current SHA256 `f60a31b0181ca4b4557d35630dbe7d9c2f59fafaccc24b12c2b895dd8dc13928`, against the retained Q936 proposal and actual canonical namespace helpers and write edges. This is an affected contract assessment, not implementation acceptance.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. Pass1 D1 is closed at the contract level. Namespace implementation and actual qualification remain pending.

## Defects

None found.

## Closure of pass1 D1

The amendment at `.claude/plans/F-X395-design.md:368-376` distinguishes a missing binding from a declared URI and selects an existing genuine named Word alias before introducing a new prefix. It explicitly handles the counterexample where q names Word but w is absent. It also distinguishes an empty default from an inherited nonempty default, without applying a default namespace to unprefixed attributes. A destination that introduces w cannot silently change an originally unbound raw w name. Such an unpreservable case refuses rather than inventing a prefixed undeclaration or rewriting opaque bytes.

This is substantive new policy relative to `crates/rdocx-oxml/src/text.rs:645-682`, where the existing alias branch is entered only for an explicitly foreign w. The planned shared naming change applies to actual modeled descendant starts as well as the paragraph root. Existing `generated_word_start_in` at `text.rs:695-742` supplies the concrete binding and generated-start operands. Selecting an alias alone is correctly not claimed to close all raw namespace dependencies.

The optional-URI use relation at plan:378-390 closes the missing negative fact. Existing `external_binding_indices_used_by_raw` at `text.rs:30800-30848` returns early on an empty supplied frame. Existing `record_external_prefix_used` at `text.rs:31019-31045` records only supplied positive bindings. The amendment explicitly requires extending that same private walk, retaining None and empty-default facts, and deriving the existing positive projections from it. It does not claim the current helper already preserves absence. Start and Empty events, actual nested local declarations, element names, prefixed attributes and existing MC/XSI value rules are covered. The actual MC/XSI decoder is `root_attribute_value_prefixes` at `text.rs:786-814`. Unknown literal values do not become guessed QName authority.

## Actual transport and publication edges

The actual paragraph raw branch at `text.rs:30009-30024` has the current member bytes and maps, while `ParagraphBoundary` at `:29886-29897` currently lacks a complete original root frame. The amendment names forwarding that frame through this existing private record. This is a proposed field/operand adaptation, not an assertion that the operand already exists there. The complete ROOT frame, legacy fallback, metadata alignment and actual raw-member receiver relation remain governed by the original proposal at plan:289-346. No field-source identity is inferred from namespace metadata.

The run path has actual retained bindings and destination context in `RunRawContext` at `text.rs:11362-11369`. Its current Source branch adds conventional w at `:11404-11406`, and its publication branch discovers positive dependencies at `:11426-11458`. The amendment requires preserving meaningful absence when the operand is complete and checking the real raw edge. It does not authorize treating the current conventional fallback as a complete source frame. Existing Field stored prefixes, revision parse prefixes and control owner prefixes provide the named owner-specific operands. The private positive closure path is concrete in `retained_root_plan` and `retained_binding_plan` at `:30452-30565`.

This obligation includes direct copies, not just calls through the positive closure helper. For example, revision Source serialization at `crates/rdocx-oxml/src/revision.rs:1442-1461` writes raw bytes directly, while its Publication branch at `:1463-1474` calls retained_root_plan. Plan:388-396 requires checks before actual affected raw copies and refusal at an edge lacking its original frame. Implementation must cover both actual paths where a newly emitted binding can affect them. This is not credit for an already implemented revision check. The same requirement applies to the named control edges and run/property raw payloads, without changing their Source roles or original admission rules.

Plan:392-400 selects one privately staged substantive paragraph emission before external paragraph publication. The existing root writer at `text.rs:22412-22480` currently writes the start before its children. Staging closes that direct-writer partial-output gap rather than relying on package atomicity. The document part writer already owns its Vec at `crates/rdocx-oxml/src/document.rs:14538-14565`. The new guarantee is limited to namespace refusal before paragraph bytes leave the private preparation, retaining ordinary external I/O behavior and prior sibling bytes. It neither runs a second semantic render nor changes getter order, parser admission, source authority or existing operation accounting.

## Preserved contract and required evidence

The original14 inputs, original A1-A9, Q934 selected revision materialization and Q937 actual error fallback remain mandatory. The unchanged Q936 storage/member contract and four Native receiver callers remain explicitly prospective. No public CT_P field, new framework, parser flag, persistent cache or invented relationship binding is selected. The additive doc-hidden receiver remains a public declaration needing the existing API/HLD/SemVer accounting. F396 RTF ownership must end before the later Native diagnostic adaptation can write that file.

The controls at plan:404-410 require actual importer admission before credit, compatible alias success, foreign and missing-prefix contrasts, local shadows, absent/default namespace contrasts, actual raw bytes and expanded names, saved/reopened decisions, caller-output refusal atomicity and package/model/source invariants. They retain the real failure frontier if an incomplete input is not admitted. This prevents a source counterexample or a refused setup from becoming false runtime acceptance. Ordinary compiler/lint and all consumer execution remain due. No source, test or runtime result is promoted by this contract review.

## Smells

None found.

## Nitpicks

None found.

## Limits and return

Only this canonical review file was written. No product, plan, status or F396 source changed. No Cargo, executable, target, controller, runtime or retired/held worktree was accessed. The review is ended and returns to INT for contract adoption and ordinary implementation coordination.
