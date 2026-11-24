# F-X358 Q653 and Q660 cached source pass 1

Independent affected-source review of the sealed retained packet. I did not author these source images. No actual source application, Rust parser, formatter, Cargo, test, binary, target, Native, archive, helper or controller was used.

## Result

Defects: 1. Smells: 0. Nitpicks: 0.

Source approval is withheld pending D1. No runtime result is claimed.

## D1: helper errors bypass the preserved witness consume

Both new callbacks apply question-mark propagation to the actual helper call before FIELD_PUBLICATION_PLAN_WITNESS.replace. A materialization error returns at `.claude/scratch/F-X358-q653-q660-cached-source-20261123/fixed/text.rs:59557`, skipping the consume at line59558. A final-transport error similarly returns at `.claude/scratch/F-X358-q653-q660-cached-source-20261123/fixed/text.rs:59732`, skipping line59733. The same code occurs in the diagnostic test module.

The helper-entry tap has already incremented/stored the witness when a later map, reservation, planning-piece or write error occurs. The current callbacks therefore leave that observation unconsumed on these real error paths. The old body held its Result, replaced the witness with zero and only then propagated the Result. The adopted contract explicitly preserves that ordering: call the consumer, preserve its old Result, then consume with the existing replace-zero operation. See `.claude/scratch/F-X358-q653-cached-insertion-design-20261123/PROPOSAL.md:97` and `.claude/scratch/F-X358-q653-q660-cached-source-20261123/controls/cached-before.rs.txt:22`.

Retain each helper Result without propagating it, consume/reset the witness, then propagate the same Result before metadata assertions or subsequent ordinary copying. Continue to defer ordinary witness assertions until its actual destination-copy Result succeeds. This preserves old error priority and the declared reset/consume discipline together. This is a source-contract finding, not a claim that a failing helper was executed or that a stale witness changed a product result.

## Other assessed source behavior

The cached Source producer uses actual captured Field context, original cap, genuine enabled work and live capture. The two original cached values supply distinct birth identities, equal own source bytes and actual current pointers. Both source and destination require Cached registrations with complete independently parsed Ruby intervals and matching selected/map lengths. The actual positive plan excludes insertion inside either complete row. Real unsupported namespace, provider, mapping or budget outcomes remain STOP frontiers.

Materialization retains actual helper/map/prepaid/mapped-copy/write Results and completes/restores leases before destination extraction. Genuine leftover batches are refused only after old success, with borrowed slot checks and actual retirement assertions. Final transport uses the real helper and original supplied output. Closed namespace/content checks, whole rows and bridge admission/completion remain substantive predicates. No private target, Root, metric, allowance, origin descriptor or favorable fixture tuple is assigned.

The two wrapper witness stores are removed and two cfg(test) helper-entry taps observe actual plan operands. Their bool identifies the actual helper, not final-validation dispatch. For the inspected existing caller paths, the plan is constructed from the same raw slice subsequently passed through the helper/wrapper chain. The planner initializes projected from raw length and only adds checked closure lengths. Its unchanged reconstructed materializer plan retains that relation. No actual mismatched plan/raw caller or added_bytes underflow was established, so no finding is reported for the new scalar subtraction. This is a bounded source conclusion, not a universal guarantee for hypothetical callers. See `.claude/scratch/F-X358-q653-q660-cached-source-20261123/fixed/text.rs:35740`, `.claude/scratch/F-X358-q653-q660-cached-source-20261123/fixed/text.rs:35889` and `.claude/scratch/F-X358-q653-q660-cached-source-20261123/fixed/text.rs:36069`.

## Independent identity checks

Authenticated all42 listed members and11 finite authority pins. Recomputed all14 numbered excerpts against their full retained source images. Independently reproduced the complete five literal edits, full forward/inverse byte equations and all four complete unified diffs. Each phase retains401 text test attributes, identical original function names and1198 selected12 attributes with the unchanged eleven other images. All24 retained-image hashes and source counts match their descriptors.

The complete fixed-to-diagnostic equation contains exactly the original three acknowledgment replacements. All other bytes are protected by the declared edit equation, including Source200 no-op, Direct and negative controls. Both virtual rosters retain5567 metadata rows and220 compiler rows. Only text changes relative to the authenticated seed, with all other219 compiler descriptors and the signed-engine descriptor exact. No live membership or Source160 content observation was made.

## Limits

Compiler, actual catalogue and cached bodies remain UNRUN. The1433 catalogue is prospective. Positive insertion through final-validation dispatch remains separate and OPEN. Source preparation supplies no cached positive, Q653 closure, complete B3, Native, provider/funding, formal or final acceptance. Root owns finding allocation and remediation. No fix was made during this review.

END
