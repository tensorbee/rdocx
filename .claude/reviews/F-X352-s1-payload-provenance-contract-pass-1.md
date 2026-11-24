# F352 S1 payload provenance contract pass 1

Independent finite contract assessment of Numbering's new proposal. **Defects: 1. Smells: 0. Nitpicks: 0.** I authored adjacent replay/envelope support. That earlier work is comparison input, not independently reapproved here. I did not author this scalar payload contract, its proposed callable inventory or S1 execution.

## Authentication and scope

Read HND first, complete CONTRACT/PINS and the actual frozen factory, program initialization, replay, selector and operation owners. CONTRACT is22588 bytes, SHA2562b766c6e0714fe96e23b6685549fb6c6083f88ac0a86fddda2da4b776378c563. All four complete source pins and both output pins authenticate. All four source rows also match saved107 INPUTS5567.

The saved107 Native membership contains24 Rust files. Authenticated the20 immutable Git blobs named in PINS against their lengths/hashes and saved107 rows, and the two frozen substituted field/comparison images against their actual rows. No named Program/Replay reference was found outside frozen N/T. This used immutable source bytes, not moving source or historical controllers. Rechecked three Program initializers, eight named Replay initializers plus Self, and five from_source call sites. The four immutable reference pins match. The plan/progress pins record the historical a3d2bafa epoch and have since legitimately advanced for separate Root-selected work. They are not falsely claimed current-byte matches. The newly selected causal-prefix direction is outside this assessment.

N denotes `.claude/scratch/F-X352-q512-normalization-fixture-test-source-revision4-20261121/prepared/crates/rdocx/src/document.rs`. T denotes `.claude/scratch/F-X352-q506-q509-strict-source-revision2-20261121/prepared/crates/rdocx/src/template.rs`. C denotes `.claude/scratch/F-X352-s1-payload-provenance-contract-20261121/CONTRACT.md`.

## D1: late replay geometry helper cannot borrow the consumed byte output

C:89-97 requires `replay_generated_body_payload(current, replaced, &output, rendered_len)` only AFTER the old replay Result has been produced. The byte continuation has already moved `output.raw` into `raw.splice(start..end, output.raw)` at T:2282, then performs the existing required-cell Result and constructs its returned Replay. Borrowing the whole `output` afterwards is unavailable because its Vec field was moved. The scalar inventory covers other partial moves but does not supply a callable adapter for this one.

This is a concrete contract callability defect, not an executed compiler result or a product regression. The prescribed late calculation cannot retain the typed `&TemplateReplay` input without a further change to ownership or the proposed signature. Resolve the input explicitly, for example by capturing the actual required scalar length before the old move and giving the geometry owner that scalar after success. Preserve the actual old splice/Result sequence and avoid a Vec clone or earlier successful geometry publication.

Citations: [proposed helper and required late call](../scratch/F-X352-s1-payload-provenance-contract-20261121/CONTRACT.md:89), [existing partial move](../scratch/F-X352-q506-q509-strict-source-revision2-20261121/prepared/crates/rdocx/src/template.rs:2282), [required successful-splice treatment](../scratch/F-X352-s1-payload-provenance-contract-20261121/CONTRACT.md:79).

## Remaining bounded assessment

The generated-owner association is otherwise grounded in N:53970-54048's real byte/scoped factories. Their actual wrapper piece lengths, successful one-program inventory and N:19641's physical owner range can establish local payload bounds without searching a header or comparing source values. Checked containment/rebase failures conservatively leave None and retain the old path. Setting body_container only from the physical owner initializer, with false for the block-control and row constructors, correctly distinguishes a Body StoryId from an actual Body container. Fresh package reacquisition and paired-copy header restoration do not inherit the association.

The program/replay scalar inventory identifies real existing construction, recursive Clone, owner moves, Source handbacks and publication partial moves. Conservative None/true defaults avoid promoting an arbitrary raw/source replay into a zero witness. The proposed enlarged scalar layout is real per vector element/clone/frame cost, with no new independent metadata reserve or Q514 policy assumed. Future source/capacity qualification remains explicitly due.

The payload geometry arithmetic uses actual local replacement and output lengths and checks final length/containment, rather than reusing absolute imported endpoints after a length change. Actual Item/reference/opaque output remains retained regardless of visible text. Nonzero gap bytes, including whitespace, remain retained. The scoped gap's convenience raw Vec is not treated as its contribution length. Existing zero block compose/repeat/finish and prior import/companion/wrapper effects remain incurred. D1 concerns only how this proposed late geometry owner receives its consumed operand.

The local zero Result design preserves physical owner/item selection at N:16317-16455 before classification. Its shared selector and byte/scoped copy owners have concrete types and at most six arguments. It does not call the old helper, catch the empty error and rescan. General helpers remain nonempty-only. Some uses the old successful copy/namespace path. None requires the exact internally produced generated association, zero payload, conservative no-retained contribution and actual Body placement at the two T:2111-2157 callers. Failed provenance and every no-item NONZERO payload keep the old error. The byte's initial empty Vec has no heap allocation, and the scoped output Vec remains after its guard.

The scoped call retains the same real operation and wrapped Source. Actual wrapper composition and old reached checks still precede the new local decision. None invents no Source, repeat or finish, while Some retains the actual old from_source work. A generated root/body range is not Source identity, receipt, currentness or input allowance. No false equality or source-presence authority is introduced.

The NONZERO gap-only success STOP is material and honest. Filtered items at N:16193-16219 omit direct section properties, so they cannot authorize arbitrary whole-payload copying or legal final-section placement. The existing gap Source producer is real, but its presence alone supplies neither placement nor missing section disposition. The proposal does not claim that actual S1's surviving newlines vanish or that the zero-only prefix repairs it. S1 count1/b1, final section/root/Body, held state and save/reopen remain mandatory. S2's paragraph-owned sections, C's earlier correspondence refusal, row/cell and other placement paths remain separate.

## Counts and disposition

- Defects: 1, the late byte-path helper input above.
- Smells: 0.
- Nitpicks: 0.

The proposed scalar provenance and zero-only boundary remain bounded supporting direction, with one exact callable correction required before source selection. NONZERO gap/section acceptance, changed-source census, actual storage realization and runtime remain pending. No source readiness, repaired S1, provider/funding/formal or final credit follows. Only this report was written. No product/live/target/Rust, candidate execution, controller/process/probe, network or held-tree action occurred. End of pass.
