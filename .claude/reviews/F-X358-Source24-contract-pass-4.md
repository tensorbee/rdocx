# F-X358 Source24 revision4.1 contract pass 4

Independent changed-contract review. Defects: 0. Smells: 0. Nitpicks: 0.

## Bound scope

Reviewed the complete operative revision2 namespace/current-state rules, revision3 writer-logical selection, revision4 producer handback and superseding revision4.1. The sole plan is1716776 bytes, SHA-256 `90aad8553e01368da68f42f66fdb528798bf4a562bea7e8ce7e9fc40281a5b2a`. The escalation HANDOVER is5718 bytes, SHA-256 `4be38cf1d42891582ffd2f000d115c02b7659f71dfeda34a0b86a9044c26e5e9`.

Actual F358 worker source remains text3030403B59e2da81, revision205443Ba358b24b and ruby95155Bbd0f87ab. These are existing Source23 bodies, not implemented Source24 source. No product, scratch, plan, progress, helper, formatter, compiler or runtime change occurred in this pass. Only this review file was written.

## Previous findings and concrete closure

The earlier contract lacked the Parsed scalar producer's selected properties and placement. Actual `insert_legacy_cache_before_end_run` at worker `crates/rdocx-oxml/src/text.rs:37972` borrows properties from its live writer buffer and constructs the dedicated cache with only the selected namespace attributes. The actual previous Field and containing run properties cannot replace that fact. Revision4 now explicitly selects the real reached producer fragments and actual same-read typed facts at `.claude/plans/F-X358-design.md:9398`, `:9422` and `:9448`. This is a declared producer/read coherence relation, not a second speculative writer or a promise that current operands already contain the missing information.

Revision4.1 removes the two remaining material ambiguities in that mechanism. At plan:9478 through :9492, actual caller paths, Ruby annotation/base/run/content positions and physical Field marker enclosures select occurrences. At :9498 through :9512, one actual root byte buffer replaces retained overlapping per-Field buffers, with concrete copy/splice and stored-result transport. At :9516 through :9538, concrete private output operands reach ordinary and deferred readers independently of incoming Source. Those are specified implementation changes, rather than an unresolved report-if-missing condition.

The existing generated-cache rules remain available from the actual `generated_result_selection` and selected result writers. Revision3's New-to-Parsed baseline distinction, generated scalar property priority, PAGE/NUMPAGES rule, effective legacy output and absent-versus-present-empty region remain operative at plan:9331 through :9385. The new Parsed producer relation does not replace those rules or reduce a live typed cache to scalar text. Previous history is retained only through the genuine whole previous Ruby clone after checks.

## Actual caller and lifetime feasibility

All three real root transactions have the required existing byte lifetime:

- Worker `crates/rdocx-oxml/src/text.rs:3238` writes the owned result paragraph, parses the same xml, then calls handback at :3261 before moving xml into owner.normalized_xml. The plan adds concrete produced rows, produced_xml and real local read output at this existing boundary.
- Worker `crates/rdocx-oxml/src/text.rs:9923` writes the current Field's actual paragraph and parses those bytes before handback at :9970. It has the same live xml and actual writer scope. Inner normalization result rows can travel with the actual result allocation through the selected StoredSourceOrigin extension.
- Worker `crates/rdocx-oxml/src/revision.rs:1306` retains the actual emit closure for ordinary and scoped writers. paragraph_xml remains live across the updated revision parse and both existing handback calls at :1428 and :1434. Actual content_start/content_end and constructed shell displacement supply coordinates. The ordinary branch must collect factual rows without converting its discarded map into incoming Source.

The existing private `MappedFieldRange` and `mapped_source_record` already bind a borrowed source slice to its real copy. `MappedFieldTransport::complete` currently exits when ruby_root is None at worker text.rs:6337. Plan:9502 explicitly requires the new plain-row completion independently of that old DirectRubyOutputBatch condition. The FieldXmlRecord and NormalizedWordOutput successful writes provide the actual destination offsets. No pointer/value search for a prepared Field is needed or permitted.

Actual `complex_field_source_parts` at worker text.rs:23159 starts its physical transcript independently of maps. This supports plan:9492's no-map projection route. The existing completion/group relocation at text.rs:22041 and :22471, with `relocate_source_interval`/`relocate_partition` at :23100/:23125, supplies concrete selected-piece structure. Extending those reached outputs avoids a new scan and preserves distinct Fields sharing a physical run. Actual producer path plus complete marker enclosure remains the selector, not the transcript or bytes alone.

The stored-result lookup at worker text.rs:3982 and registration at :4113 already use the actual live normalized_xml allocation. Plan:9506 confines numeric sidecars to that same selected allocation and actual outer-copy path prefix. It neither searches equal buffers nor creates another Source origin. The existing registry lifetime can own numeric metadata without retaining another XML payload Vec. Actual metadata/path copies and saved property/token payloads remain charged work, as required by plan:9512.

## Ordinary and deferred reader closure

The current `parse_ordered_field_result` at worker text.rs:18796 uses the actual constructed p shell and one existing Reader. Plan:9518 adds its private optional output while preserving mapped cursor selection and actual shell displacement. `WordParagraphReadOutput` and `WordBlockSourceMaps::append` already provide concrete owner-path result records at text.rs:21445 and :21470. Their selected new factual output is distinct from source-bearing collection.

This distinction matters in the actual revision parser. Worker `crates/rdocx-oxml/src/revision.rs:2164` currently publishes its nested map output only when both output and input exist. Plan:9528 explicitly keeps that old source-bearing conjunction while moving new ruby_publications whenever the factual output exists. It does not turn ordinary input=None into a fabricated WordFieldInput or activate the old source observer.

The two actual deferred seats are also concrete. Worker revision.rs:873 reparses only when content is absent or semantic_fields_pending, and revision.rs:1414 explicitly materializes the already-selected refresh result when the prior view was materialized. Plan:9530/:9532 adds output to the existing parse_accepted_revision_content and substantive physical-content core, preserving those exact conditions. Plan:9534/:9538 carries output through the existing semantic-projection recursion and replaces the factual subtree only when its old reparse actually occurs. It prohibits provisional/final duplicate rows and a new read merely to obtain metadata.

The CT_R reader already has actual successful rPr/raw/token values at worker text.rs:15951, and Ruby projection already holds physical sources. The selected extensions retain those facts from that same construction before later mutation. The plan names every private core on that transport path at :9520. None for unrelated callers keeps the old no-new-collection mode. Some at the three selected roots cannot become a permissive missing-row fallback.

## Invariants and qualification

Scope, full path/kind/slot and current-state guards remain substantive before cloning. Full instruction/form/legacy output, rPr/raw/token kinds, region presence and placement are not inferred from scalar equality. Producer fragments supply the independent Parsed selection, and the reader snapshots must still agree with the actual current parsed view. No global equality or immutable lexical replay selector is relaxed.

Actual newly read nested Field rows must be forwarded to the final retained current objects before whole Ruby replacement. The current handback's canonical revision Arc is saved before COW at worker text.rs:18018, and existing alias synchronization follows the loop. Plan:9538 preserves that real construction proof. A numeric row cannot choose an alias, import a neighboring receipt or establish Source membership. Source maps and ordinary factual output retain separate roles.

Plan:9504 gives explicit complete-copy and checked relocation rules, including partial cuts, holes, overlaps, duplicates, true empty boundaries and actual replacement rows. Plan:9540 keeps new factual failures late after old writer/parser/resource Results and preserves failed-prefix work. Existing no-Ruby and output-None callers retain their old operations. There is no new public API, allowance, observer framework, forced parser or XML writer.

The required matrix is adequate for this contract change: actual Parsed bold-end-run dedicated-cache/owner split, paired and Empty marker, independent base/rt, generated and retained current selection, mapped and ordinary insertion/MoveTo, materialized and genuinely deferred Simple revision, nested prepared Fields/Rubies, equal/shared-Arc physical siblings, real copy/splice-hole negatives and canonical/legacy alias consistency. Real independent expected properties and unchanged strict Weak/raw/value/no-font and complete partner functions remain required. Q2067's flush and Q2069's two source-correct fixture corrections are unchanged.

## Disposition

The previously missing handback is now selected with concrete producer, root-buffer, occurrence, caller and ordinary/deferred read operands. No further contract defect is established by this pass. INT may adopt revision4.1 for normal implementation. This is not source approval, compilation, a successful required positive, G1/LOCAL/provider completion or final acceptance. Applied review must verify the implemented transport, actual work and every preserved failure frontier. All original Source23 outcomes and unvisited tails remain historical.

Defects: 0. Smells: 0. Nitpicks: 0. Review END.
