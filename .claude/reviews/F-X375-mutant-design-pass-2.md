# F-X375, semantic mutant design, pass 2

**Verdict**: 0 defects, 0 smells, 0 nitpicks. Pass1 D1 is closed for the targeted candidate-metadata successor. This supplies static candidate qualification only, not fixed GREEN, compiler acceptance or a killed mutant.

Independent assessment of INT-authored F375-mutant-proposal2. The reviewer authored neither proposal nor Source6/7. Read successor HANDOVER first, original HANDOVER, actual pass1 report, Q154 adoption, complete old/new mutant metadata, exact retained Native reference and the implicated assertion sequence. Only this canonical report was written. No project/controller import, AST execution, Rust/Cargo/formatter/test/control, source/packet edit, process/target probe, cleanup, status/approval or Git mutation occurred.

Packet-relative citations below refer to `.claude/scratch/S96.1-restart-20261116-1/F375-mutant-proposal2/`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Targeted closure and preservation

`MUTANTS.json:218` now identifies M9's raw-vector equality at Native4279, exact message and left0/left1/right0/right1 expected vector at4285. It explicitly marks the later combined serializer/control assertion4304 unreached. The reference confirms that sequence at `REFERENCE-Native.rs.txt:4279` and `:4304`. Reverse stable boundary sorting changes the coalesced raw vector to right0/right1/left0/left1, while the earlier all-zero position assertion remains satisfied. The earlier raw-vector failure is therefore the correct static assertion frontier. This implements pass1 D1 without changing the mutation or any assertion. Q154 adopts precisely that correction at `docs/sprints/CURRENT_SPRINT.md:1358`.

Complete parsed old/new metadata comparison finds exactly one changed field, M9 deciding_assertion. All11 candidate IDs, literal shipping edits, scopes, offsets, preimage/postimage hashes, occurrence cardinalities, selectors, expected exit classifications and false applied/compiled/killed fields remain identical. No new semantic or execution assertion is introduced. The earlier detailed candidate/type-plausibility and first-error analysis remains historical and applicable at that unchanged scope, including limits on claiming execution of both branches from one first failure. Its report hashes `f6523e8e39745d730d2a20300660ef55ab60cd53a5720b05e5193afca4130bc3`.

The whole inert Native reference is byte-equal to proposal1 and remains Source7 `e69dcadb9dd9e746720eefe04adeac7d46e806979b10526cce951b18a4d4bf7f`. REFERENCE-MANIFEST1 is byte-equal to the preserved original manifest. All4successor manifest members independently match their actual hash/size/fullmode/mtime records. The successor manifest hashes `bf253a06e610f759234fd54fcbf6072623db24b578313dcaec085c8ff472f6bb`.

## Qualification boundary

No candidate has been applied, compiled or killed by this review. Actual fixed GREEN and positive test membership, separate source/controller/target authority, honest restoration mtimes and catalogs, current/archive preservation, actual compiled assertion failures and actual waits remain required. A compile/setup failure is not a kill. Earlier static product or formatting reviews supply no runtime acceptance. Installed bindings, scoped/HLD/preparation/integration and all original final obligations remain due. Review ends and control returns to INT.
