# F-X358 Source14 applied pass 1

Independent bounded increment review. Defects: 2. Smells: 1. Nitpicks: 0. I did not author Source14. This pass audits its association increment and preservation of the earlier deferred graph, not the correctness of my earlier CP13 implementation. No source, scratch, progress, plan, formatter, compiler, runtime or target changes were made.

## Defects

### D1. Late association work overflow does not become sticky association failure

At .claude/scratch/F-X358-Source14-association-20261203/text.FINAL.rs:16299, field_association_forward installs the forwarded section without checking invalid produced by its own reached work. The caller's valid-and-not-invalid operand at :20254 is evaluated before this helper's source COW and ID construction. The COW accounting at :16251 and ID payload addition at :16131 can therefore newly overflow. RubyPublicationWork::add at :6911 only sets work.invalid. push_field_association_id still returns true after that overflow, so the helper can leave association_error None and the caller can return a true metadata-validity bit at :20265. A later operation with a fresh work holder can then treat this persistent witness as valid. The existing new overflow test at :77094 starts range_visits at MAX before validation, so it does not distinguish this late owner frontier.

The completed-result owner has the analogous gap at .claude/scratch/F-X358-Source14-association-20261203/text.FINAL.rs:23041. Its new collection or equality visits can set the real holder invalid while the IDs compare equal, leaving completed_association_preserved true and avoiding the sticky error at :23081.

Recommendation: at each new association owner, mirror invalid newly reached during its COW, collection, comparison or install into the existing sticky association_error before publishing a valid association state. Preserve the actual counters, original old Result and all old child operations. Add a genuine parsed-owner control whose checked work overflows during the final association copy/install after successful prevalidation, then verify that a fresh holder and repeated forwarding cannot recover a valid witness. Cover the completed-result owner separately. No allowance, fabricated source or blanket failure on unrelated owners is needed.

### D2. Weak-only source detachment omits the new fixed allocation cost

At .claude/scratch/F-X358-Source14-association-20261203/text.FINAL.rs:16247, the accounting decision recognizes only Arc::strong_count greater than one. Arc::make_mut also allocates a new Arc backing when the single strong owner has Weak aliases, moving its value and disassociating those aliases. That is a real path here: actual origin registration stores a Weak to the parsed source at :4277. The source helper then reaches :16249 with copied false, so it records neither fixed association allocation storage nor any distinction from a truly unique strong/no-Weak source.

This case must not be charged as a clone of the association Vec. Its ID buffer is moved. However, the newly allocated source backing still contains the additional declared association members whose fixed size the helper exposes at :16114. The adopted contract at .claude/plans/F-X358-design.md:10635 explicitly requires fixed enum/mode storage at its reached lifetime and disallows free headers. The existing clone/COW test at text.FINAL.rs:76978 creates a second strong owner, so it does not cover this branch.

Recommendation: distinguish actual shared-value clone, Weak-only detachment and no-allocation mutation at the existing COW seat. Charge the new fixed association storage for a real Weak-only backing allocation, without charging a duplicate initialized ID payload or moved Vec capacity. Preserve the actual Arc operation, source-map capture before COW and old None/public-COW resource treatment. Add a real initial-registration Weak-alias control and a unique/no-Weak contrast, using destination-relative storage facts rather than invented allocator capacities.

## Smells

### S1. The old private constructor has become a forwarding-only wrapper

At .claude/scratch/F-X358-Source14-association-20261203/text.FINAL.rs:12072, Field::parsed now only supplies an empty association tuple to parsed_associated at :12081. All substantive construction lives in the second private method at :12092. The surviving direct calls are the genuine Empty constructor at :19537 and the existing test at :68904. This is not a public compatibility boundary. It introduces the forwarding-only wrapper prohibited by AGENTS.md:103.

Recommendation: keep one substantive private parsed constructor with the ready association operand and mechanically migrate the Empty and direct test call operands. Preserve their fixtures and assertions and record that narrow call-site exception explicitly. A trait, generic constructor, new public API or duplicate constructor algorithm would add unnecessary indirection.

## Verified scope and preserved behavior

Read HANDOVER first and authenticated every member of the actual top-level26 array manifest, SHA-256 7a181162de001cc8db40231fdeee2a6a1611bb78b4c6a6793e4091ea82d70ff7. Current text is3349229 bytes, SHA-256 651f4109b2915adc9d4328caef288f0b63f679e18ae5d45773d92b1141483954. Current progress is160126 bytes, SHA-256 237028b0ecdea308ba996789275469f515d3cb31b915de7409f5571c8d9ae8aa. Governing canonical is1881454 bytes, SHA-256 ef91d00afacf94db1eb3db7b26dfafc07a149dd43740adf6b01babdfff55f735.

Independently reauthenticated all7807 live tracked hashes and permission modes against the final snapshot. Only text.rs differs from the captured CP13 baseline. All7806 other tracked files and all index bytes/modes are exact. Removing only the new Source14 test block recovers the entire1455630-byte old test module, SHA-256 57e8fdd55f6bc5394fa8e01fb884cb11dba57d64645ac84e7af922258ba11ac0. The old Source24 controls and original test bank are therefore preserved, including the CP13 controls. The added six Source14 bodies remain UNRUN.

The reviewed representation is private Parsed state: one ID vector, sticky error and optional nonzero cache/suffix boundary. Constructor capture occurs before the first actual source allocation and registration. None and forwarded-empty Some(1) remain distinct. Forwarding validates local expected/current association and full argument/switch roles before the old ID rewrite, propagates descendant failure through the existing old recursion and replaces a repeated suffix instead of appending another one. New previous Fields do not acquire inherited Parsed authority. Fresh current_map capture and register_forwarded still use the actual current source, not inherited IDs as physical proof.

The new RunFieldOutput association variant uses the existing direct-owner encounter walk and stops at each Field while traversing real Ruby children. Ordered capture uses the existing AcceptedRunOutput traversal and typed boundary ordering. The old Paths/Found/Fragments projection hooks are kept separate. No source ID allocation, parser, source/fact hold, public endpoint, collector global/TLS, module or file was introduced. Existing affine admission remains separate from the supplemental association storage summary. Actual initial-import, public COW, layout and final resource evidence remain outstanding rather than free.

The six authored controls cover genuine parsed cache substitutions, mixed full instruction ordinals, repeated forwarding and forwarded leaf mode, argument/switch/deeper-cache substitutions, malformed sections, grouping/detachment and actual ordered/nested constructors. They do not currently resolve the late overflow and Weak-only accounting cases above. No passing build, runtime, provider, whole retained graph or story completion is inferred. END.
