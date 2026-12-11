# F-X387 Q1435 ordinary ingress contract, pass1

Verdict: **2 defects, 0 smells, 0 nitpicks**. The named ordinary entry and explicit F0 arena cost address the actual missing initial operand. The proposed routing does not yet close the real table-context chain or distinguish synthetic users of the promoted fragment wrapper. Do not implement this ingress amendment until those routes are reconciled.

## Authentication and independence

I did not author this ingress proposal. HANDOVER authenticates as96cbe68bc4d4a4f1a974a277ef1766051286f8719c65e1d038c65ff6afa6ad0d. All ten payloads authenticate against manifestbc330b3441a43d509261f5d582e682b98b3e982f103a683ac560d5f4c8e6b2f9. PROPOSAL is5e4a5dee and full PLAN-PROPOSED is81f9fc0b. Its exact approved canonical8dd0593a bytes remain a prefix. The four copied lower beforeimages authenticate. The actual document/table sources also match their SOURCE-PINS05b310c8/30d040dd.

This review uses those frozen inputs, not the active worker. Earlier arena/OnceLock contract assessment is retained only at its unchanged scope. No new representation is assumed implemented, and check3 is not evidence for this proposed ingress.

## Defects

### D1, table/row/cell handoffs drop incoming Completed or Initial context

`.claude/scratch/F-X387-lower-implementation1-20261129/Q1435-INGRESS-PROPOSAL1/PROPOSAL.md:25` says nested paragraphs under an initial control reuse Some and allocate no second arena. At `:43`, Completed reparses must reuse the existing arena/bitmap rather than create Initial. The proposed document/table edits enumerate the paragraph factories and direct control calls, but provide no producer operand through the intervening table readers.

The actual active control reader receives FieldProducerRead at `BEFORE/crates/rdocx-oxml/src/content_control.rs:3297`. Its direct paragraph branch forwards it at `:3319`. Its table branch at `:3377` instead calls CT_Tbl::from_xml_with_prefixes_and_owner_bindings_at_depth_and_maps with reader, prefixes, bindings, depth, root, control_facts and maps, with NO producer. The row branch at `:3411` and subsequent cell branch have the same kind of handoff. The actual table/row/cell core signatures in `crates/rdocx-oxml/src/table.rs:4683`, `:4136` and `:3679` carry no producer. Finally the cell paragraph initializer at `:3737` uses Default and therefore producer=None.

With only the selected call replacements, a paragraph below a table in an observed control reaches the new ordinary initial entry as None. It then creates a new Initial arena even when the real containing control had Some Completed or Incomplete. That violates the single containing consumption/bitmap contract, can abandon required parent overlay consumption and assigns a new initial interpretation to transformed output. It also invalidates the proposed no-extra-arena resource/control premise. Direct p children passing Some do not cover the real table/row/cell chain.

Close the actual transitive chain explicitly: name existing substantive table/row/cell signatures/callers that transport the real reborrowed mode and coordinates, with legacy wrappers staying None. Paragraph/control adoption below those readers must reuse actual Some, including Completed/Incomplete, rather than recover authority from a newly promoted None. Update the bounded ownership/API scope and exact counters accordingly. Require a real nested control/table/cell Field case in both Initial and Completed/Incomplete paths, with parent consumption, arena count and old-error behavior observed. No blanket None promotion, extra parser or Source guess is an acceptable substitute.

### D2, promoted fragment admission is also used by synthetic projection/validation callers

`PROPOSAL.md:23` routes ordinary standalone fragment admission through the new initial entry, while promising synthetic/semantic callers keep generic None. The actual wrappers do not already separate those roles.

`BEFORE/crates/rdocx-oxml/src/text.rs:23636` public from_xml_fragment calls from_xml_fragment_admitted, which calls from_xml_fragment_with_properties at `:23652`. Its shared final reader call at `:23692` uses Default producer=None. Promoting that shared standalone path therefore affects every existing caller unless their route is explicitly changed.

There are concrete nonordinary users. The Field cache validation path constructs FIELD_CACHE_VALIDATION_SCOPE plus freshly emitted Field XML and a synthetic closing paragraph, then calls the same from_xml_fragment at `BEFORE/crates/rdocx-oxml/src/text.rs:8332`. comment_projection_paragraph constructs projected XML by deleting selected spans and returns that same wrapper's result at `:20100`. The annotation probe removes marker ranges and reparses through it at `:20952`. These calls do not already target the retained generic entry, so saying they keep it does not establish a callable route. Some return models used by further semantic work, rather than merely dropping a validation result.

The contract must explicitly classify the real shared-wrapper callers and give their concrete no-new-origin route, preserving old source admission/namespace/error checks. Ordinary genuine fragment construction may select Initial as proposed. Synthetic/semantic validation/projection must retain None, or an actually supplied Completed/Incomplete context where already required. Do not infer the distinction from None, generated tag spelling, equal XML or Source maps. Freeze the finite actual caller migration and add a discriminator through an actual synthetic caller beside the genuine ordinary fragment positive. The generic None core by itself cannot preserve these exclusions if its callers now reach the promoted wrapper first.

## Smells

0 smells found.

## Nitpicks

0 nitpicks found.

## Sound bounded material retained

The underlying missing initial operand is real. Ordinary body and cell paragraph factories at `crates/rdocx-oxml/src/document.rs:14908` and `crates/rdocx-oxml/src/table.rs:3731` call the reader with Default None. Complex assembly occurs after the event loop, too late to install tokens before earlier aliases. The proposal correctly rejects a late project_complex_fields-only holder or a second XML recognition pass.

The named CT_P entry is substantive: it owns an actual local arena, bounds, cleanup and final handoff, with existing Some forwarded rather than renewed. The distinct CT_Sdt initial entry has real ordinary document/table users and no public signature, module, trait, feature or Source addition. The scope expansion beyond compatibility initializers is disclosed rather than silently applied. D1/D2 concern its incomplete actual routing, not the existence of these entries.

InitialParagraph draft metadata at `PROPOSAL.md:33` grants no origin before exact closing bounds. Final validation creates origins only from recorded successful adoptions after old reader/assembly/registry/namespace success. Empty token aliases and the adopted take-before-seal/single-assignment discipline remain required. No old Err/None becomes an earlier new error or positive proof. Rooted versus consumed-opening bounds, actual parent path, original component capture geometry and namespace roles are explicitly distinguished. Required existing capture-copy geometry cannot be replaced by numeric base addition or a late XML/model search.

The resource clarification at `PROPOSAL.md:43` honestly includes every real initial reader arena, including F0, actual event/path/slot/input capacity, atomics and failed attempts. It preserves separate Source/work ledgers and gives no quota or zero-cost claim. Rooted F0, simple/complex, earlier alias, independent equal-byte arena, genuine late error and meaningful entry omission controls are appropriate. Their incoming-mode/legacy exclusion rows must become actual routed cases after D1/D2 closure, rather than assumed topology.

## Remaining scope

This is an unapplied contract proposal. It supplies no actual new API callability, compiler result, completed recipe, Native27, OLD/FIXED, LOCAL or final acceptance. All original27/A1-A12, old Result/resource/namespace/opaque/Source contracts and final riders remain. Independent approved recipe work may continue while this ingress amendment is remediated through normal authoring and a different affected assessment.

Only this review file was written. No source, scratch, worker, canonical/status/HLD, Cargo, target, process, Native, Python or Word/UI execution occurred. END.
