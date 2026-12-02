# F-X387, Q2114 diagnostic contract, pass 1

**Reviewed**: Source99 proposed single borrowed cfg(test) diagnostic in the existing nested parent equality refusal. Independent contract review against actual Source98 declarations, Eq and Debug implementations. No source, plan, compiler, runtime or target action.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. The bounded diagnostic is feasible and preserves the deciding check. No representation repair is approved by this pass.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Exact failure seat and borrowed context

The existing branch at `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:12744` evaluates input_field != current_field once and immediately returns the original error. At this seat both parent references, both selected observations, roots and path are already live. The proposed tuple at `.claude/plans/F-X387-design.md:10929` can borrow them without a new function parameter, lookup, parse, inventory, clone, Eq replay or fabricated observation.

The tuple exposes both selected field indices/result paths, actual input roles, stories, owner paths, slots, bounds, part spans/hashes, source strings and namespace bindings. It does not recursively format the entire observation or its FieldSourceMetadata. The inner target tuples have eleven elements and the outer tuple has six, so the proposed concrete tuple shapes fit the existing standard tuple Debug implementations. Formatting &*path is a shared reborrow of the existing mutable Vec, used only for this statement. That borrow ends before the unchanged Err return.

The plan at `.claude/plans/F-X387-design.md:10920` preserves all earlier owner/source budget checks, the existing if evaluation, Err text and recursion order. The diagnostic is reached only after the original equality returned false. It introduces neither a second deciding comparison nor a new semantic success path.

## Eq visibility and Debug boundary

Actual GuardField at `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:19144` derives Debug for all its fields. Its PartialEq at line 19244 decides instruction, form, cache, flags, legacy data, instruction/result child guards, graphs, qualified display or fallback segments, and available readonly boundary/source/model channels. Both full borrowed parents expose those operands. The readonly metadata/control/boundary types also have Debug for their actual comparison data.

Inspection includes nested FieldInstruction/FieldArgument Debug, actual lower Field::fmt at `../rdocx-s961-f-x387-codex/crates/rdocx-oxml/src/text.rs:6162`, OrderedFieldResult::fmt at line 6840 and the actual Field equality at line 14575. Their printed state includes the instruction, caches/runs/ordered paragraph, flags and legacy facts needed to understand the nested semantic selectors. Producer recorder fields omitted by those custom Debug implementations are not compared by the inspected Field Eq. Lower CT_Revision Debug at `../rdocx-s961-f-x387-codex/crates/rdocx-oxml/src/revision.rs:357` exposes its equality operands. Its read-context Debug only reads the existing raw-map length and does not lock or enumerate the registry. The actual length accessor returns a scalar.

The printed full parents contain additional non-Eq bookkeeping. In particular ordinary GuardField Eq selects display comparison only when both displays are Some, otherwise falls back to segments, and compares optional readonly channels only when both are present. Raw printed Option differences, physical addresses, paths or capture bookkeeping therefore cannot independently establish the deciding unequal member. The proposal correctly retains the actual Eq implementation as the offline authority and does not add a speculative equality helper.

The added borrowed formatting does not invoke GuardField Clone, its work-observing counters or another equality. No Source/work mutex guard or RefCell borrow is held across this existing tree seat. The selected direct occurrence fields are immutable strings/scalars/ranges. Inspected nested custom Debug paths do not obtain the producer/work locks that this tuple deliberately avoids. Shared Arc contents may be formatted recursively, but no new strong or weak handle copy is selected.

Formatting and stderr I/O still have real cost and their ordinary failure behavior. The contract explicitly excludes this diagnostic run from resource/timing/memory acceptance. A formatting failure, absent marker or earlier failure must remain the actual observed frontier, not a claimed causal result. The proposal does not promise allocation-free or infallible formatting.

## Causal limits and preserved obligations

The actual test source at `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:75209` contains the controlled and ignore_formatting loops. The tree helper has no live outer options argument. Roots/path and actual source context can identify the printed occurrence, but the proposed marker does not itself name the Boolean iteration. The contract explicitly forbids inventing such a label or asserting a particular unequal member before actual readback.

The source-supported Simple/Complex data-placement and end-token asymmetries are plausible hypotheses only. The proposal leaves all semantic Eq, ordinary fldData/source protection, source budgets, readonly channels and child association checks intact. The separate ancestor representation-repair discussion remains unadopted and must not be applied just because this diagnostic contract is clean.

Current Native build/catalogue and the complete original issue425 body remain required for the diagnostic epoch, preserving all preceding cases and later tails. The existing 23 earned passes retain only their explicitly proved unchanged applicability. Applied review must verify the actual single diagnostic insertion, then actual owned END/readback must identify every Eq-relevant difference. Diagnostic removal is a separate reviewed epoch before final qualification. This review grants no current GREEN, LOCAL/provider, client, resource or final-gate credit.

## Authentication and handback

The two-member causal packet authenticates, manifest SHA-256 `bf88b0ab3219e4f54f996530569ad3afa8b4be6c8340c361412b07d06cf540e7`. Actual HANDOVER is 9,761 bytes, `98b4228eddf33f330909370c55360e762e857a79a02fae196a603615ad957652`. Its execution/source/progress evidence pins authenticate. Its earlier 1,262,027-byte canonical pin is preserved as an exact prefix of the current appended plan, rather than misrepresented as the current full-file hash.

Actual sole plan is 1,272,755 bytes, `3e6979616473a8c5eab0e512c92556599c923e82d542430a514167b8f627d1e1`. Worker remains work/f-x387-codex at bef4ff6611bfc0061a78ea66673a30f44b55496e. Actual comparison remains Source98 `06a2cde4899a7e0ccbb83cf7e6ec50d695079c413918689b756fa494167a3057`, and no proposed marker exists in it yet.

INT may adopt this exact diagnostic contract, then separately serialize the Source99 writer lease after the pending lower qualification as specified by the plan. No source lease or compiler/runtime authority is created by this review. END.
