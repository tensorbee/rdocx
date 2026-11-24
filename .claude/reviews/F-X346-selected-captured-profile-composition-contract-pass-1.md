# F-X346 selected captured-profile composition contract pass 1

**Scope**: Independent NEW composition assessment of the selected strict external captured-event profile with Q733, Q728 and Q732. This is not whole-plan approval or an unchanged-packet confirmation.
**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D1. Specify the single-stage joint query/member finisher handback

The selected event-domain recipe defines finish_captured_event_query(stage, field, output) as producing a CapturedEventQuery or an unavailable batch contribution. The member recipe separately declares finish_captured_parent_members(stage: LegacyCapturedSimpleStage, field: &Field, output: LegacyCapturedFinishOutput) -> LegacyRetainedBatch. That second declaration takes the same owned captured stage by value, and its member-only acceptance description moves the classified member payload into the batch. No composed callable declaration specifies a borrowed event-query subcall, returned remaining stage or one joint return carrying both the issued query and independently classified members. See .claude/scratch/F-X346-q729-getter-wording-correction-20261123/CORRECTED-PROPOSAL.md:35 and .claude/scratch/F-X346-q675-captured-parent-member-route-design-20261123/PRODUCER-CONSUMER.json:4.

The governing selection requires exactly one real stage/birth packet with sequential borrows and forbids taking or cloning it twice, but does not replace those separate finisher recipes with an exact joint interface. See .claude/plans/F-X346-design.md:5938. The member proposal says the finishing operation maps both row and member metadata, which states the intended invariant, but still leaves the query-producing callable and its returned ownership unspecified. See .claude/scratch/F-X346-q675-captured-parent-member-route-design-20261123/PROPOSAL.md:31 and :38.

This is a missing required composition handback before source selection. Implementing the two existing descriptions independently can consume the stage in one finisher and leave the other without genuine birth/domain custody, or omit a member contribution when the own query is unavailable. The latter would violate the selected requirement that accepted member-bearing sources contribute independently of own-row/query outcome. It cannot be fixed by cloning a birth, another capture, equality lookup or a fabricated complete-empty value.

Recommendation: select one exact substantive three-input accepted-source finisher consuming the stage once and returning one LegacyRetainedBatch containing both the optional issued captured query and independently classified member payload. Specify the event-query operation as an explicit bounded borrow of that same stage inside the joint finisher, or replace its old stand-alone recipe with the joint operation. State the exact output/classification for NoOwnForm, unavailable own query, member-only accepted source and metadata failure, while preserving older Pending and member completeness. Resolve the adopted callable records together before dependent source edits. No new duplicate finisher, wrapper-only operation, arena or cloned stage is needed.

## Smells

None.

## Nitpicks

None.

## Other composition observations

Q728 keeps new rows and pending queries outside the historical arena. Its owner Complete/Deferred/Unavailable distinctions, physical/candidate batch separation, scalar destination updates and real move/splice commits support the required whole-batch survivor transaction. Members must extend that same payload, not create a second publication or become contingent on an own row. Missing accepted output, unknown selected producers and moved-from tombstones cannot establish complete-zero.

The selected captured-only census consumer may build its owned complete view locally and borrow it while resolving the owned captured queries before returning the batch. The canonical semantic scope remains separate, while its outside-component IDs still affect multiplicity. The selected new BeforeRun/AfterRun eligibility is explicit, rather than an old intrinsic fabricated from hypothetical canonical geometry. Historical unselected statements in immutable packets remain chronological and are superseded by the explicit selection only within its bounded scope.

Q732's stored input reference remains a local synchronous original-input borrow. It cannot be stored in owned state/query/scope or extended beyond a child buffer's lifetime. The final resolver must receive the actual still-live original input through its cohesive output at that read boundary. No extra stored reference or owned source is required by the described finalization. Source/caller proof must show that actual order, but an UNRUN borrow proof alone is not a finding here.

Q733 adds only its exact ordered encoded-canonical-w then literal-w profile. Its32 scalar and4096 exact-profile byte-policy charges remain separate from member/event/pass/name/growth work. All use the same original Q669 ledger and earliest Pending, with no second primitive issuance. Real old semantic Result retains priority. Ordinary None and private mixed suppression remain inert for new work. Actual updated new-metadata widths must be paid without changing old model/arena widths.

No additional defect is raised merely because source/type/borrow/compiler/runtime, same-instance positive/negative tests, full producer/member/read-end completeness, funding/provider/full B2 or formal/final gates are disclosed as pending.

## Read account and limits

Read only the expressly governing sole-plan selection/adoption sections and the permitted HND/proposal/callable/predicate/ownership/protection records of the corrected event-domain, member-route, Q733, Q728 and Q732 contracts. Authenticated the four supplied manifests by their exact identities and their accessed documentary members. Corrected event-domain proposal SHA-256 is `3d50ad36de3ccd742c0155d6e7bf7dbc12712bb92867ec9380a1199a96f3105c`. The component manifest identities are member-route d9ef5a1193a0214d93d33b6771259d2b65bd52979e35672d013859f2dee1d30d, Q733 d73c390ea9e125ac5d6a1c8621a3bdbb0c7b48485f63385d9b07663803418388, Q728 089417ede00bdcca39a4a88a963c89119e976149efec56ca68f5500f2adb66f6 and Q732 452e7dfd40d8b4ed5948ab7a87c0fee9039f815edef0805632a901e873af3697.

No source excerpts, predecessor graph, product source, actual tree/path, artifact, executable, target, Native/archive, held tree, controller/helper/process, network, compiler, formatter, parser or runtime was opened or invoked. Initial combined displays truncated. Bounded follow-ups and complete permitted component records supplied the exact callable clauses cited above. No truncated middle is credited as reviewed evidence. Only this report is written. Earlier ended reviews remain unchanged. No remediation/shared record/status/ID/source/baseline action occurred. Review END.
