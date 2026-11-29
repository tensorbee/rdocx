# F-X378, partial reference affected implementation, pass 2

**Verdict: 0 defects, 0 smells, 0 nitpicks.** This is a bounded independent assessment of the partial-tail repair following the prior old-reference implementation review. It is not the full F378 microscope, successor GREEN, SourceSome/comments qualification or provider completion. No implementation, test or contract clause was authored in this pass.

## Source and evidence

Read `.claude/scratch/F-X378-partial-reference-source1-20261127/HANDOVER.md` before its members. Independently authenticated all 29 payloads against manifest SHA-256 `9fcb75cbbaf73bacf99d9be3e12e91b403f8f964b64262bdc10857cfad7ad61b`. The immutable fixed field image has SHA-256 `6a8bd1cf42d2ac5a36132a056ca4d3244b4d6aa614abdd6c3ed62b4010394763`. Inspected the full source diff, complete changed census/handoff functions, unchanged callers and both HLD diffs. Forward-applied images equal each fixed image and inverse-applied images equal each before image. No patch, helper, Cargo or fixture execution occurred here.

Citations below are to `crates/rdocx/src/field.rs` at this immutable fixed epoch. Test image 5c377 is unchanged. The declared HLD04 and HLD12 changes state partial-tail preservation and paired normal-admission controls. They add no new completeness admission rule, publication policy or fixture outcome.

The prior independent `.claude/reviews/F-X378-old-reference-implementation-pass-1.md` identified same-Q118 D1: an unrelated appended B bookmark caused the census to reject an ordinarily retained partial complex field at EOF. Its separate Q1134 constructor finding is not a new finding here. The current production initializer at field.rs:19482 retains actual source_part, source_id from old_id and destination_id from id alongside its existing allocation/relationship data.

Read the actual RED result and preparation HANDOVERs before their evidence. Independently checked the three started/waited receipts and six raw hashes for attempt `F378-BASE-20261127T145824Z-4c81ea01`. Actual exits are LIB 0, catalogue 0 and body 101. The aggregate visits 32 rows with 29 PASS and three FAIL. N-F-END is an actual PASS at `03-BODY.stdout:26`. The partial partner's actual incomplete-stack error remains at `03-BODY.stderr:1370`. The result packet records the no-new-B normally admitted save/reopen partner and the unrelated-new-B refusal. This report does not replace that retained RED with a successor result. Its later failed-case save/reopen assertions were unvisited.

## Compatibility repair

At field.rs:8142, `FragmentReferenceCensus` separates completed occurrences from unmatched pending fields. At field.rs:8305, EOF returns both collections instead of imposing a new nonempty-stack refusal. An unmatched field is not promoted to a completed reference.

At field.rs:8325, the original and current pending stacks must have equal depth. The pairwise comparison retains kind, expanded physical path, enclosing stack, collecting state and full logical instruction. Each actual carrier path and its logical content must also agree. Carrier text and CDATA decoding populate both the aggregate and per-carrier logical values at field.rs:8278 and field.rs:8287. Thus split partial instructions cannot pass merely because their combined string remains equal after a changed carrier distribution. Offsets may naturally move after A, so byte-offset equality is not substituted for actual structural correspondence.

The pending collection never enters the edit loop. Only `.completed` occurrences are zipped at field.rs:8355. This removes the supported compatibility cause while preserving a refusal for an actual original/current unmatched-tail mismatch. It does not authorize remapping incomplete instructions or accepting malformed XML through a different parser path.

## Completed references and publication boundaries

The entire completed loop was independently compared with the before image. It is byte-identical except for accessing `.completed`. Existing kind/path/stack/carrier-order checks, actual completed A-map logical prediction, original target identity, completed-A precedence over appended-B keys, scalar edits and physical complex-carrier edits remain intact. Completed complex instructions retain the prior legitimate first/full and later/empty aggregate policy. They are not subjected to the new unmatched per-carrier-content comparison.

No-new-B returns before either census at field.rs:8320, and the caller's appended-name condition at field.rs:7725 remains unchanged. The main publisher at field.rs:7733 remains conditional on actual nonempty edits. Earlier-note identity selection still binds kind, actual original part/id and actual allocated destination id before current-reference work. At field.rs:7816, an empty note edit set continues before coordinate rebasing or Source publication.

For actual changed note references, the unchanged child suffix check and current physical owner frame bound the rebased edits. The scoped branch at field.rs:7845 still requires the actual current fullpart Source for its exact part/storage pair and uses the existing operation and scalar publisher. The ordinary branch changes only that actual destination part. No broad prepare, old producer replay, new Source capability or model fallback was added. The partial-tail repair itself adds no Source operation. Q1134's real constructor fields remain present.

These are actual source observations. They do not establish successful old-note SourceSome execution, scoped-comments current-producer ingress or every original Source-domain callability boundary. The prior ordinary earlier-note PASS cannot discharge those separate obligations.

## HLD and categories

HLD04's amended owned clause at `docs/hld/04-opc-and-packaging.md:2505` describes preserved pending stacks and completed-only editing. HLD12's amended clause at `docs/hld/12-testing-strategy.md:5135` retains normally admitted no-B and unrelated-B partners, raw/source preservation and no unnecessary parser/producer work. Both describe the implemented bounded invariant without claiming the unrun successor.

Defects: 0. Smells: 0. Nitpicks: 0. No supported new correctness, panic, contract, OOXML or structural issue was found in the affected repair and callers. Prior D1's source cause is resolved. Actual successor GREEN remains pending.

## Pending and handback

A separately authorized successor must qualify the unchanged same-32 body, including the no-B/unrelated-B partial partners and completed main/note/simple/split-complex controls. Known T0/F341 and SNone frontiers remain. Real old-note SourceSome, scoped-comments current producer, original Source-domain qualification, no-new-work observations, meaningful mutants, full independent microscope, strict/scoped/provider/integration and final gates remain due. No full32 GREEN, completion or policy expansion is inferred.

END. Only this report was written. The worker report lease is released to the integrator. No source, test, plan, scratch, status or native state was changed.
