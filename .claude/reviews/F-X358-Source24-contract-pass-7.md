# F-X358 Source24 revision4.4 contract pass7

Independent changed-contract assessment. Defects:0. Smells:0. Nitpicks:0.

## Scope and actual read predicates

Read the complete operative revision4.4 proposal in sole plan1747296B SHA48432d35a6f69cdca2e603371ec6c11755c0d02e9648d9c2b2870cef0ae972e1, together with binding4.3 admission/source-disposition and4.1 producer/read/alias rules. Read stable Source24 BEFORE revision.rs,205443B SHAa358b24b3d7bd6729832b3f02bc47ef95aec8d90148a987ff68d47c209463b9a. The live author's incomplete implementation was not treated as qualified source.

All frozen citations below refer to .claude/scratch/F-X358-implementation-source24-20261202/BEFORE/crates/rdocx-oxml/src. The actual internal revision facade at revision.rs:625 stages its old source output when output.is_some OR input.is_some at :635. The physical content parser at :2153 selects extra_maps, text_facts and nested_maps from the old output Option before the final Some(output)/Some(input) append at :2164. Root's Q2090 distinction is substantive. Preserving only the final append conjunction would not preserve old observing work.

## Separate factual output is feasible

The selected trailing ruby_output:Option<&mut WordBlockSourceMaps> on the existing try_from_raw_with_read_output, parse_revision_content_with_facts and substantive internal from_raw_with_read_output cores separates new factual collection from those old predicates. The existing facade's staging, resource checks, typed success/ordinary None policy and attach_read_context remain controlled by their old operands. Existing callers supply None to the new parameter, while real required handback callers supply their actual separate Ruby destination.

The actual refresh at frozen revision.rs:1403 currently passes mapped.as_ref().map(...) as its old source output. The proposal preserves that exact selection while using a different local collector for Ruby facts. Separate local values make the two mutable borrows feasible. The contract explicitly prohibits passing two mutable references to one whole map and prohibits appending source collector contents a second time as Ruby rows.

Inside the existing one CT_P read, old extras/texts/nested locals and their old selection stay unchanged. Only WordParagraphReadOutput.ruby_publication receives the new Ruby collector. Its completed ruby_publications are moved with the real RevisionParagraph path after that same successful construction. The old source-bearing nested_maps destination remains distinct. Existing WordBlockSourceMaps::append at frozen text.rs:21470 already provides concrete component-prefix movement, and its selected Ruby extension can move only the new rows without copying source rows or typed snapshots twice.

This changes private data transport, not the actual parser, source cursor, admission role or constructor sequence. It does not introduce a new wrapper-only facade, public method, observer factory, callback, TLS selector or incoming Source. Old callers with the new output absent create no new factual vector contents or property snapshots. New actual staging, row/path/range movement and snapshots remain real work.

## Continuations, errors and source obligations

The existing accepted semantic parser and physical/semantic projection chain gain the Ruby factual output selected in4.1. They had no old source-output parameter to repurpose. Their actual source input/read context remains separate, and only the old genuinely required parse can replace the corresponding factual subtree. No second read, forced semantic branch or provisional/final duplicate is selected.

The internal facade publishes new Ruby rows after old successful construction. The old input resource receipt and ordinary parse error/None policy remain unchanged. New factual failure cannot outrank an old parser/resource Result or turn missing required data into a successful empty collector. Scoped source rows still obey their exact old conjunction and source-role rules.

Adopted4.3 actual model admission versus real mapped/read-context requirements remain binding. Source-output presence, Ruby-output presence and input presence grant none of those roles. Prior source snapshots, pure New disposition, ordinary model-only Parsed absence, required prior record preservation and exact same-view forwarding remain unchanged. Canonical/legacy alias synchronization still follows the original construction proof and complete current-state/source checks.

## Required qualification and disposition

The proposed matrix distinguishes all four input/old-source-output combinations, including the real input=None/output=Some branch. It additionally distinguishes ordinary Ruby-positive old-source-output=None, mapped Ruby-positive old-source-output=Some, old source-only output with Ruby=None and old neither-output. This directly rejects the Q2090 wrong implementation that enables old source collection merely to collect new Ruby facts. Original source identity, error priority, constructor counts and genuine deferred continuation assertions remain required.

No contract defect, smell or nitpick was established. INT may adopt the separate-output correction for the affected reader branch. Actual source implementation, different applied review and genuine required outcomes remain pending. This review claims no compile, repaired positive, G1, LOCAL/provider or final acceptance.

Only this review file was written. No source, plan, progress, scratch, helper, compiler, target, process or runtime change occurred. Defects:0. Smells:0. Nitpicks:0. END.
