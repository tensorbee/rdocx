# F-X358 retained namespace piece contract pass 1

Independent bounded design audit. Defects: 2. Smells: 0. Nitpicks: 0. This pass assesses the proposed producer receipt and its current consumers. It does not approve source, claim executed behavior or close the expressly unresolved namespace-use boundary.

## Authenticated basis

Read the full proposal HANDOVER, 16791 bytes, SHA256 92a03afa31232777d91f71518c6146f64eab979c938b722ec68369f7082f9791. Authenticated both members of its manifest586579a7ca15f37e8b85f19fb8e7f032a688359df9383ab3583e76c34985ade3 and every declared PINS input. The sole canonical remains1855133 bytes, adb70a4ca1e4030ee0a8309c63c2265112b50f02cdb8ba20edb58cb46f43ed0a.

Authenticated the actual38-member CP7 array437657c40fd917b362ad957a8aa14122e3f9969d4956304aba2d68fb05955a78 and all45 members of CP8 array5023db700cfdbc0a6a6125abfa523811923d0ea0ed98cd35d40df688d3647f82. Read the cached-association revision2 eaba927147b0f932508b73322d30f9178870f7374db9e4441788e69d188a424e and its different clean contract2 review28837a1ec62ea92b6041341f9fe25d8ef6c81c562bcd91a162abe842bea9a1fa. The proposal author is different from this reviewer. My earlier CP7 applied review found the work/visibility defects subsequently addressed in CP8. I did not author those repairs or this proposal.

CP7 citations below abbreviate .claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT7/SOURCE/crates/rdocx-oxml/src/text.rs. CP8 uses the corresponding INTERFACE-CHECKPOINT8 source. Proposal citations name .claude/scratch/F-X358-Source24-retained-namespace-piece-proposal-20261202/HANDOVER.md. No live target, compiler, controller, process observer or running evidence was accessed.

## D1. The proposed Source context check misses destination-only prefix acquisition

Proposal HANDOVER.md:53 calls comparison of all captured source bindings against destination bindings a strict sufficient check. That comparison is one-sided. A nondefault prefix absent from the captured source is not visited, even when the actual destination introduces a binding for it. Default absence and implicit xml receive explicit treatment, but other absent source prefixes do not.

Consider an opaque retained QName using a prefix u that is unbound in the source context, with all captured source bindings preserved in the destination but an additional destination u binding. A full byte-identical copy preserves the QName spelling while it acquires a namespace. The proposed comparison passes because there is no captured u entry to compare. The analogous case can accompany an otherwise correct w override. Checking the actual inserted w URI does not constrain u.

This is distinct from the disclosed healthy UNUSED-binding difference. It is a USED originally unbound prefix acquiring meaning. The existing complete Publication planner explicitly treats that acquisition as an error at CP7/text.rs:44040 through44048. The Source borrowed/override route cannot supply the missing proof: prepare_raw_with_word_override_in at CP7/text.rs:43765 may return the raw slice without scanning, and raw_uses_external_word_binding at :45193 and :45202 considers only the w use and can return immediately. Proposal HANDOVER.md:51 correctly preserves those old choices and forbids an additional inventory, so its claimed sufficient relation must itself cover absence.

For the bounded conservative proof, compare the union of source and destination inherited prefix names, with absence represented explicitly, normalizing absent default and implicit xml as already specified. Exclude only an inserted prefix whose exact source meaning and covering declaration are independently proven. A destination-only binding must decline this conservative proof unless actual existing use/local-declaration facts independently prove it harmless. Do not add a parser or call external_namespace_uses again.

Keep the healthy unused-difference and local-shadow obligations pending wherever that conservative relation is stronger than necessary. Do not make those healthy inputs permanently unsupported or claim universal completion. Preserve old parser/planner/I/O errors before any late metadata refusal. A finite negative must distinguish a used unbound source prefix from a newly bound destination prefix, alongside a genuinely unchanged namespace context and an actual locally covered declaration. This is a design sufficiency defect, not a claimed executed product failure.

## D2. The scoped Retained Some caller cannot reach the promised final-streaming branch

Proposal HANDOVER.md:27 adds a receipt operand to write_retained_roots_final_transport. HANDOVER.md:29 names the existing final-validation branch as a real Some path, and :61 requires owned versus final-streaming controls through the real selected Retained caller. However, the selected Retained caller creates its own fresh Writer<FieldXmlRecord> at CP7/text.rs:32535 and passes that writer at :32553 through32560.

The final-streaming branch requires that very writer's address to equal final_validation_writer at CP7/text.rs:32973 through32979. The final role is installed for the distinct borrowed outer writer at CP7/text.rs:6995 through7001. Its documented invariant at :6970 through6972 explicitly excludes nested normalization writers. Beginning a Ruby publication writer at :32550 selects the handback target and does not install the final-validation role. Thus even a Retained record emitted during an outer final publication remains a separate intermediate record and cannot enter this final-streaming branch.

Proposal HANDOVER.md:31 keeps all other new receipt callers None. Consequently the proposed final helper Some operand and its promised real-Retained streaming discriminator have no current consumer under the stated scope. A helper-only test or assigning the outer role to the nested record would not repair that contract.

Defer the final-streaming receipt operand and its Some-only control from this bounded lane, leaving the old final writer and its existing None behavior unchanged, or separately name a genuine current final-writer receipt consumer with its actual source/cohort/path/receiver operands and complete lifetime. Do not copy or forge final_validation_writer to make the nested record qualify. The selected owned Retained record can still carry its truthful receipt through the existing successful intermediate-record-to-final-output copy. This correction does not waive any independently required final publication acceptance.

## Other assessed producer boundaries

The Source disposition is a genuine current concern. paragraph_content_mapped_in at CP7/text.rs:19487 writes XmlWriteRole::Source, and the selected Retained call preserves that role. The proposal correctly includes the actual Source raw/override helper chain rather than assuming that a Publication planner always runs. Its copied-input cursor is explicitly independent of source_map availability, correcting the real owned emitter's conditional raw_cursor update at CP7/text.rs:44357. A numeric receipt must remain independent of prepared maps and DirectRubyOutputBatch.

The copied/generated partition is concrete for the owned routes. The old planner already has each root's start/open_end/end and selected binding indices. Recording those operands in the same planning pass, then observing the existing Generated/Escaped actions once, can identify complete declarations without a new parse or predicted replay. Metadata events must remain zero-byte observations and must never return a new earlier error. The old actual writes, escaping order, map operations and prepaid reservations keep their existing priority. A prepared insertion becomes a committed receipt only after the old caller's successful output operation.

The proposed Retained arm is appropriately distinct from Produced rows. It avoids zero marker ranges, fabricated property/token rows and expected data copied from the returned reader. Original input copy ranges remain relative to the selected raw cohort. Only output ranges relocate through the real destination copy. The aggregate still requires independent current/cohort association, source/fact holds, full current-state/raw checks and the actual read result. Matching copy bytes cannot supply Source, an Original role or a missing original child association.

## Required CP8 enum-consumer reconciliation

The enum adaptation must include the current implemented CP8 consumers, not an earlier unmetered struct clone/equality path. CP8/text.rs:6878 copies stored rows through copy_for_publication at :6913, and same_stored_ruby_publication_rows at :6859 dispatches to same_for_publication at :6882. Preserve the actual exact-allocation selector in register_result at CP8/text.rs:4180. These are existing real consumers of this handback value.

Produced preserves its existing complete fields and checks. Retained must copy its path, cohort coordinates, copy entries and declaration entries without copying XML or acquiring a source hold. Its copy/declaration vectors and owned prefix/URI strings need initialized payload and actual destination capacity accounting at their executing seats. Moves cannot be charged as additional deep copies. Output relocation must leave original input ranges and source-opening intervals unchanged.

The metered consistency comparison must distinguish enum variants and compare every Retained field, including copied input/output ranges, declaration kind, source opening/cut, output interval, prefix and URI. Use the same reached, short-circuit comparison discipline as CP8, including actual UTF-8 prefix/URI comparisons. Do not derive a deep equality and then account a second walk. Update prospective formulas from actual enum width and actually performed discriminator/field checks before execution. Existing ordinary equality may remain available for values/tests, with no claim of physical authority.

The proposed general work requirements at HANDOVER.md:57 and old-error requirements at :59 support this migration. They do not authorize resurrecting the CP7 copy/equality omissions. None gains no receipt vector, namespace-event stream or context inventory. Any fixed planner/enum layout effect must be measured honestly rather than described as zero storage because no vector backing was added.

## Smells

0.

## Nitpicks

0.

## Limits

The explicitly open differing-unused-binding/use-inventory case is not counted as a third defect or silently resolved by the conservative check. No universal namespace qualification, generated producer handback, complete provider, installed, resource, hash or final gate is claimed. No compiler or test was run and no Root session was operated. Only this review file was written. END.
