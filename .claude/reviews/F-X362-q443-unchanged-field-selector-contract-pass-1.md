# F362 unchanged Field selector contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Independence and authentication

Independent assessment of the new supporting selector proposal. I did not author it. Adjacent historical F362 design/Native test work and preceding factor reviews remain comparison roles, not independently recertified here.

Read HND first, complete CONTRACT/PINS and actual pinned writer, predicate, simple-source and mutation owners. All five reference pins and both output pins match lengths and hashes. CONTRACT SHA-256 is4fcd2ab3872d276b8783c3b39a2086557e9a4113ca51d317096583bfdc7f23d0. Current authority1d78c68b/progressd93465b2 matches its author context. The requested report was absent. No source/live/target/Rust or execution occurred.

T denotes .claude/scratch/F-X362-q515-retained-map-guard-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs.

## Exact old branch and borrowing

The proposed private one-input unchanged_parsed_field_source preserves T24560's ordering: invoke actual is_unchanged first, then match actual Parsed source and borrow its raw Vec. Elided output lifetime is the sole Field borrow. Returning raw_xml.as_slice adds neither a source clone nor a new owner. The unchanged old raw writer body accepts the same borrowed bytes through its existing slice parameter.

The replacement remains after actual begin_field_output_prefix, source-context selection, new-field emission setup and complete ordered-result handling. Prepared ordered normalization and recursive return are explicitly excluded. Some preserves the same synchronous raw-output arguments and errors, while None ends the selection borrow before the existing rewrite/fallback path. No prior guard or source/namespace/budget work is moved.

The helper is substantive eligibility-plus-source selection, relying on the ONE canonical is_unchanged implementation. It does not reproduce that predicate or expose a raw-source public API. It has one argument, no new type/trait/generic abstraction and no forwarding framework.

## Distinct existing consumer and real cost

simple_field_source at T17989 matches singleton Field and Parsed/Simple BEFORE its guarded is_unchanged call and returns word_prefixes. Keeping it byte-exact is essential: calling the new helper first could add predicate recursion/allocation for New or Complex owners. Its downstream actual parsing/resource work remains untouched. The new helper is not a replacement for that different form-first contract.

T8327-8387 supports the stated canonical decision: ordered pending/current span checks, typed cache rejection, New source rejection, instruction equality plus nested source identity, cached result and actual source metadata. FieldInstruction derives PartialEq including raw at T8958, so a raw-spacing mutation is a real discriminator. Metadata includes actual legacy/result-published/dirty/locked and recursive cached children. cached_fields_in_source_order can allocate, so the proposal correctly refuses an allocation-free or globally earlier-work claim.

At the old writer frontier, invoking the same predicate once retains real evaluation, allocation, panic/abort and guard ownership. The hypothetical early terminal consumer remains unimplemented and must separately account for earlier predicate work. Some is current raw eligibility only, not Source, map, scope, installation, output budget or funding authority.

## Genuine control feasibility

Actual parsed simple and complex fixtures can prove returned slice pointer/length/bytes without constructing FieldSource. Independent current clones permit cache/dirty/lock/raw-instruction/semantic-instruction changes, while holding the real original source identity. Restore-to-original checks follow canonical current values rather than a newly monotonic dirty bit.

set_cached_runs at T6773 installs actual typed state even with equal visible text, supporting the proposed typed-cache discriminator. The real FORMDROPDOWN fixture at T45361 and set_legacy_form_value path provide a substantive legacy mutation. Keeping the current cache equal while actual current legacy form differs can isolate metadata without altering stored original facts. Existing nested source-identity/cached-child and typed writer controls supply genuine continuation discrimination and remain protected.

These are future meaningful controls, not executed passes. Missing/unsupported producer premises must remain their real first failure. No fake Parsed source, cached original metadata, child or Source token is authorized. Exact source/type/strict/body qualification remains due after independent changed-source assessment and Root selection.

No concrete defect, smell or nitpick was identified. This finite proposal does not implement terminal eligibility, Body/root/paragraph context, map precedence, no-writer composition or public API. SourceReady, funding/provider/formal and final gates remain pending. Only this report was written, with no source/shared/live/target/controller/process/probe/held-tree action or new execution. End of pass.
