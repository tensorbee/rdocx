# F-X358 Q645 correspondence trace source pass 1

Independent bounded source assessment. Review END.

Defects: 0. Smells: 0. Nitpicks: 1.

The reviewer performed earlier adjacent B3 source and runtime assessments, but authored neither this temporary trace implementation nor its governing design. Those earlier artifacts are not independently recertified here. No source, test, actual tree, target or shared delivery record was changed. No compilation or execution was performed.

## N1. State the insertion coordinate unit explicitly

At `.claude/scratch/F-X358-b3-lower-q645-trace-source-20261123/SOURCE-PROOF.md:9`, the forward/removal instructions describe original offsets and matching inserted byte sequences without specifying the offset unit. The corresponding application instruction at `.claude/scratch/F-X358-b3-lower-q645-trace-source-20261123/INSERTION-LEDGER.json:10` has the same ambiguity. The first text offset at `INSERTION-LEDGER.json:25` is 140287 Unicode text positions, not UTF-8 bytes. Two additional UTF-8 bytes precede that location in the frozen text image. Therefore direct byte slicing at that number does not locate the insertion.

Specify that `offset` and removal positions index the decoded Python Unicode text, and that `bytes` and SHA-256 describe UTF-8 encoded insertion contents. State that inserted text length, rather than encoded byte length, governs text-slice removal. The source equations are correct under that interpretation. This finding concerns reproducible evidence instructions, not Rust syntax or source behavior.

The reviewer initially used byte slicing for a context display, producing misleading token boundaries. That interpretation and the resulting preliminary syntax claim were withdrawn before this report. All final source checks use the actual Unicode text positions and retained current files. No source was applied or modified during either check.

## Authentication and preservation

Authenticated all 50 direct manifest members against their recorded sizes and SHA-256 values. The manifest identity is `b19b5985ac6c48cf1fe3337d17e174208c5c7d80f441ae159672f53100241d4c`. The HND identity is `27c961e2ad1c66989ef0fba9c0fb4104708ffa5bd4ba314672bbb07e3bfb0789`. The source proof identity is `63c3b7ec84c5cb526d7e328f4d8a37d2e173254c84e79ddbe75a276919025a18`.

Independently reconstructed every current file by descending original Unicode text offsets and recovered every before file by ascending removals. All 65 exact inserted fragments have the recorded encoded sizes and hashes. All twelve before images equal their direct uninstrumented Q641 to Q644 fixed predecessors. Only text and document change. The other ten images are wholly equal. Complete test-module suffixes and all 28 complete common control bodies match their recorded hashes and remain byte exact. Case2 retains its real public operation, premises, assertions and expected failure. These checks substantiate the protection claims at `SOURCE-PROOF.md:15` and `SOURCE-PROOF.md:17`, without relying solely on asserted boolean receipts.

The 65 actual line-map positions identify cfg(test) blocks. Their kind counts are 34 FIRST, 22 DELEGATE, one CARRY and eight STAGE. FIRST and DELEGATE identifiers exactly match the adopted selection inventories. The virtual rosters retain the same 5567 metadata keys and 220 Rust/Cargo keys as the immediate predecessor, with only document/text rows changed. The signed Source160 engine row and other selected files remain unchanged. This is virtual retained identity evidence, not a fresh actual-tree observation, as explicitly bounded at `SOURCE-PROOF.md:39`. No binary, archive, Native source or recursive predecessor campaign was inspected.

## Actual insertion behavior

All 65 inserted blocks were inspected against their actual surrounding source. Every original statement, guard, argument, assignment and Result expression is recovered exactly by removal. One-line guards retain their original call inside the same block. The FIRST blocks check the existing borrowed failure Option before its original store. Generic incoming causes are checked by value on the existing Copy enum, declared at `before/text.rs:3449`. Representative current locations are `fixed/text.rs:3569`, `fixed/text.rs:3596` and the existing batch failure store at `fixed/text.rs:3846`. These checks neither consume the cause nor create a new failure.

The CARRY block at `fixed/text.rs:3689` observes existing local Some(Correspondence) immediately before the unchanged Root initializer. It does not relabel carry as first creation. DELEGATE blocks identify existing Correspondence calls and leave first-transition reporting to the actual owner store. The 14 Size/Allocation-only stores remain outside the FIRST selection.

The additional detail expressions at `fixed/text.rs:4222`, `fixed/text.rs:4253` and `fixed/text.rs:5134` read existing primitive sink, serial, length and boolean values. They introduce no owner clone, Weak operation, map lookup, parser, traversal, model/registry/ledger lock or retained loan. Some logs execute while an original capture guard is held. Standard stderr formatting and synchronization add real diagnostic overhead, which `SOURCE-PROOF.md:27` discloses. This is not a timing or resource-cost equivalence claim.

All eight stages follow the actual completed boundaries. The final Field stage at `fixed/text.rs:27782` follows the old fallible copy. Cached write/extraction stages are at `fixed/text.rs:29987` and `fixed/text.rs:29995`. Assembly stages are at `fixed/text.rs:30435` and `fixed/text.rs:30536`. Scalar rewrite/extraction stages are at `fixed/text.rs:32499` and `fixed/text.rs:32517`. The closure stage at `fixed/document.rs:7633` follows the old w14 and constructor-admission Results and immediately precedes the old Ok(source). No producer is repeated. A completed old boundary can coexist with previously stored metadata failure and does not establish healthy metadata, consistent with `SOURCE-PROOF.md:31` and `SOURCE-PROOF.md:33`.

## Pending execution and scope

Fresh affected check, strict Clippy, LIB and own catalogue, followed only by unchanged actual case2, remain unperformed for this packet. Source inspection establishes no actual first setter or cause. The required observation is the same original operation failure with genuine FIRST/DELEGATE/CARRY/STAGE evidence. Changed premises or errors, missing transitions or new panic require STOP. Ambiguous propagation returns to design, as required at `SOURCE-PROOF.md:43` and `SOURCE-PROOF.md:45`.

Every temporary log must be removed before a permanent repair is accepted. Source193/run6 history remains immutable. This assessment supplies no product fix, new source authority, quota or funding waiver, provider readiness, full B3, formal completion or final acceptance.
