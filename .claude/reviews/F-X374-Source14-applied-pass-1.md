# F-X374, Source14 applied implementation, pass 1

**Reviewed**: Frozen Source14 changes to five existing files, 1134 added and 138 removed lines against Source13.
**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Scope and source identity

This is an independent applied-source assessment. The reviewer did not author this implementation or its approved namespace contract. The microscope and voice adapters and their canonical instructions govern this pass. F-X374 is approved and in-progress. The sprint checkout is sprint/s96.1. The assigned ordinary worker is work/f-x374-codex at dd8df2fe28acc1286d916edd363aa2841e6f97f0.

Read HANDOVER before the material under `.claude/scratch/F-X374-Source14-Q1858-namespace-context-20261201`. Independently authenticated all54 members against manifest `d6f1ee8b5c0534e8fa3563bc40ff825c3caac81d58fc625bb932ae596e658b02`. The review binds the frozen before/after images and full five-file diff, not the worker's subsequently changing Source15. The approved composed contract is331226 bytes at `5b3f48015c1f8bd866f89c48b44e03f667e201cc1b094e6cff15190b4ff7bdb2`. The operative Q1858/Q1862/Q1863 and Q1864 selections, original acceptance and consumer boundaries, and different contract reports39d0ca75 and b8787a63 were examined.

Frozen afterimages are lower drawing.rs188695 bytes at60ebf321, lower text.rs2424973 bytes at8717abd6, Native comparison.rs2964399 bytes atb9dc46ac, Native epub.rs atbe8325c3 and Native document.rs5558187 bytes at8c11f07b. The included lower document.rs remains81dfcc3f. Read preservation, inverse, complete source/track inventories, applied seats, public literal census/client, callable/work notes and all ten added tests. The external literal client remains source preparation only.

## Defects

### D1, Q-S961-INT-1869, existing direct drawing test omits the new destination operand

`crates/rdocx-oxml/src/text.rs:38042`

The frozen Source14 test calls `drawing.write_xml_role_in` with writer, role, source context and emission only. The actual private signature at `crates/rdocx-oxml/src/drawing.rs:2749` now additionally requires `destination: &[(&str, &str)]` at:2755. This call therefore cannot compile in the test target. Its surrounding control at `text.rs:38035` compares the public standalone writer's existing error and output with checked emission, so the corresponding explicit destination is empty. Add that fifth operand without changing its fixture, expected error, output or ledger assertions.

This finding is established from the frozen source itself. Root and the author separately reported E0061 from their actual Source14 combined CHECK. The reviewer did not execute or independently qualify that compiler receipt. A subsequently reported Source15 repair and successful check do not change the finding or compilation state of this frozen Source14 pass.

## Smells

None.

## Nitpicks

None.

## Other aspects examined

The two ordinary public vectors are present at `drawing.rs:478` and:1455. Constructors, the existing exhaustive literal and the fresh EPUB projection initialize them explicitly. Derived complete equality and cloning include their actual values. The material public source/layout change is disclosed. The previous Anchor projection-only field remains separate. Metadata does not acquire a Source or model-input role.

The actual Inline and Anchor reader calls at `drawing.rs:2585` and:2680 hand over their actual decoded retained ancestors. The new branch at `text.rs:12260` requires the genuine resolved complete empty MC grant set and matching remaining actual dependencies, after subtracting the actual prior lost-wrapper closure. It finishes the incurred fact before moving the stored raw, incoming map and existing namespace-use vector. Missing, incomplete, nonempty-grant and unproved states retain the prior substantive closure. Anchor uses the already-created scoped parse image for its separate old projection selection only when dependencies were deferred.

The CT_R branch at `text.rs:11724` obtains its actual run scope after the existing run-scope installation. Source selects its actual child context. The wrapper overlays its actual declarations at `drawing.rs:2765`, then passes the explicit destination to both concrete container writers. The three public drawing/container facades select an empty destination. Empty new metadata retains the old raw passthrough. Nonempty metadata checks actual external dependencies, respects raw-local declarations and inserts only missing destination bindings. The part-owned frame route is preserved, rather than changing an intermediate child to standalone output.

The private plan at `text.rs:33610` retains the actual slice event, span, bindings and checked output length. The one piece visitor at:33653 serves two substantive consumers. The writer reserves complete output before synchronous chunks and applies conditional prepaid transport to the actual chunks. The owned consumer retains output, map and MC ordering. EOF separately preserves reservation, actual fact clone, raw copy and unchanged map. Namespace escaping uses the existing namespace selector. No full intermediate XML buffer, extra root parser, invented incoming map or metadata-funded input is introduced by this factoring.

The shared comparison walk at `comparison.rs:3480` seeds only actual binding/envelope namespaces. Watched values supply names only. It checks the finite resolved modeled seats, root kind, complete fragment, QName and character law, references, expanded attribute duplicates, default namespace distinctions, declaration scope restoration and opaque token continuity. The actual private result has the classifier and paired predicate as substantive consumers. None preserves the original classifier vector and makes the paired predicate fail. The two drawing-signature seats, two textbox-identity seats and separate projected-main-textbox seat classify before their existing raw erasure. Complete model equality and old source/frame/relationship gates are retained. Paired success changes analysis copies and preserves the actual projected vector used for publication.

The ten added tests have meaningful explicit controls for same-parent versus standalone and moved output, authored declarations and legacy passthrough, lost wrappers and MC, map/EOF/sink-refusal ordering, modeled versus opaque namespace use, lexical and namespace failures, token continuity, actual versus watched supply, Native textbox publication and whole/frame body agreement. Their assertions were inspected as source. They are not described as executed acceptance evidence.

Independently reconstructed the Native document beforeimage by removing exactly the one new test. The entire original comparison test suffix is byte-exact. The included lower document before/after images are byte-exact. The diff does not weaken the original strict-owner test, exact930 Body oracle, source locator, changed-owner negative or existing malformed/atomicity tails. The cfg-test Field cleanup remains a separate historical source epoch.

No additional cited defect was found in the changed production logic, panic/overflow paths, namespace preservation, selected comparison policy or structural justification during this static pass. This does not assert general OOXML canonicalization or complete feature qualification.

## Evidence still required

Source14 is not compiler-clean because of D1. This review ran no compiler, formatter, catalogue, BODY or public client. Actual tests, sensitivity mutations, original owner/930 Body/public regression tails, scoped verification and repeated independent microscope remain required on repaired source. The five HLD impact files are intentionally still unchanged in this packet and must be updated before formal verification.

Actual F405 inherited-parent composition and caught-refusal success checks remain future source work. Current F374 does not expose a fictional F405 helper. Original F374 cards and acceptance criteria, same-input installed bindings, schema/order and unknown XML checks, resource qualification, hash49, Word, hosted CI, three-host SemVer and release duties remain pending. No historical success is rebound to these new bytes.

Only this review report was written. No source, plan, progress, status, sealed material or held worktree changed or was traversed. No Cargo, runtime, target, executable, controller or process probe was used. Review END and return to Root for a distinct remediation phase.
