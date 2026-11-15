# F-X366, contract, pass 1

**Reviewed**: Independent nonauthor design-contract audit of canonical draft c9b11737 and immutable candidate3edc07ff against original oracle6e13fa84. Candidate changes one existing lower file, 269 added and 2 removed lines against its tests-only predecessor. No formal implementation microscope or approval is claimed.

**Verdict**: 0 defects, 0 smells, 1 nitpick.

## Defects

0 defects found.

## Smells

0 smells found.

## Nitpicks

### N1, stale dependency description in the spec reference

`.claude/plans/F-X366-design.md:29`

The spec-reference bullet still describes F366 as no-dependency scope. Its header at line6 and current HLD14 at line9985 correctly require F-X367. Update the descriptive bullet when reconciling the draft so it does not contradict the adopted Q101 dependency. This does not change the actual pending dependency or authorize a claim.

## Mechanism and contract checks

The original operand is Option/Arc inequality, not a custom reflexivity contract. The candidate preserves that exact operation through negation on each miss and fallback. It stores only the completed bool, including false, under an ordered address pair. No pending success or reverse-pair folding appears. None shapes preserve original behavior. Every other CT_Revision field expression, ordering and prefix sorting/multiplicity remains unchanged. Excluded pending and read_context fields remain excluded. See `/private/tmp/s961-f366-design-oracle3/revision-original781a.rs:373` and `/private/tmp/s961-f366-design-candidate1/revision-candidate-frozen.rs:413`, `:499`.

Root entry clears completed metadata. Nested guards join only after successful borrowing and checked depth increment. Bypass guards prevent descendant cache participation following a failed join. No map borrow spans the original recursive inequality. Completed insertion follows actual comparison and checked try_reserve. Reserve or post-comparison borrow failure preserves the computed bool and permits later recomputation. Guard drop clears metadata at the final active root, including unwind. TLS AccessError is handled by try_with. An arbitrary TLS initializer panic is not caught or represented as ordinary fallback. The draft states that limit. See candidate `:390`, `:443`, `:465` and canonical plan `:51`.

Address keys retain neither paragraph nor Source allocations. For the pinned production call path, both borrowed revisions keep their concrete owned descendants and immutable paragraph Arcs alive until the equality root returns. Ordinary scalar/string/vector/property comparison and the existing custom Field and bookmark comparisons provide no user callback into this private scope. Field cached runs and ordered paragraphs are borrowed from stored owners, rather than temporary newly constructed paragraph keys. Mutation through mutable access and Arc::make_mut occurs outside these immutable comparisons. The read-context weak registry is excluded by the unchanged revision equality policy. This is a concrete current-graph premise, not general memoization permission. See candidate `:338`, `:499`, canonical `crates/rdocx-oxml/src/text.rs:7331`, `:8652`, `:9613`, `:17301` and `crates/rdocx-oxml/src/content_control.rs:1305`.

The examined graph includes paragraph runs/properties, Field instructions and stored caches, nested and legacy revisions, control/table/cell descendants, drawings and typed text boxes, Ruby annotations and OfficeMath. Compared leaf values use stored integer/unit/string/enum data. Drawing and font helper methods returning f64 are not stored floating comparison fields reached by this helper. No hypothetical NaN test is required or credited. The units are integer wrappers at `crates/oxml-core/src/units.rs:6`, `:41`, `:76`. Future F358 graph or equality changes invalidate this pinned premise and need reconciliation before composition.

Metadata allocation is additional ordinary comparison cost. Root HashMap state, successful reserve growth, prefix sorting and Field display projections are not universally allocation-free or charged Source work. The map has no fixed product quota. Allocation fallback can retain the old expensive work. The mechanism does not remove recursive stack use or prove all equality work linear in XML bytes. No public API, new module, Eq marker, parser policy, Source authority, input credit, writer permission or namespace/schema change is introduced by this candidate.

## Evidence authenticated and inspected

All listed contents of the following five manifests authenticated exactly in this audit:

- candidate1, 23 files, MANIFEST SHA256 5d2194e704fa2488df552de3d24eb7408eb180f06b6343c30339dbe5400d435c.
- original oracle3, 25 files, MANIFEST SHA256 8baf6f74f0b297ab582a54a6af0180f01c69b0d54b1a03ac17232d7436c3ce38.
- Native1, 27 files, MANIFEST SHA256 f1f6cb02fc2af5f465830192848219064dbd75fa854926975913aed5c6605b0c.
- diagnostic5, 25 files, MANIFEST SHA256 5097920eb040790978e14034c48685f9ef305e6ddf5b54ec1e33cfe552dd6f3d.
- diagnostic6, 27 files, MANIFEST SHA256 43db2fb220473b4899a7cb109e91754a06170db3a572326192adebeceeb83828.

Exact candidate Source SHA256 3edc07ff47c9e0c6937e1eed61beb5bb22c62ee33abe9ad1ec752c9c1eda7ef6. Exact original tests-only oracle Source SHA256 6e13fa84b5fe3396082aaebf82266f16f67dcd4b5b1dd2ec03d34be0a09e1183. Pristine original revision SHA256 781a40f7a661503e54ed81a0a20341f4253fb73afe6286bb04bd9a1e0e5e6acf.

The five original oracle helpers/test bodies remain byte-exact in the candidate. Their assertions and setup were inspected, including actual checked cached-run/comment-range setters, unchanged raw versus typed edits, legacy-only edits, private bookmark position, prefix order/value/default/multiplicity and excluded state. Original45 observations and candidate45 observations agree. The candidate's four additional tests inspect completed false/true and direction, root resets and same-address edit, COW, independent Arcs, thread separation, nested scopes, unwind cleanup, inactive borrow fallback and the actual reserve-error branch. These are applicable recorded executions, not new executions by this reviewer. See candidate `:3939`, `:4094`, `:4135`, `:4181`, `:4199`.

The candidate lower artifact45275653 has actual compiler0 and9 selected tests PASS. The separate 1330-byte nested31 fixture observes31 full paragraph comparisons,465 hits and31 maximum keys, with root metadata empty afterward. These counters count actual miss execution and successful lookup. They do not qualify the distinct public1815-byte fixture. The caught test panic is an asserted unwind discriminator, not an uncaught failure.

Native1 compiled the actual non-test candidate dependency, then the exact public1815-byte first rebuild did not return within its supervisor bound. Diagnostic5 observes both model-equality operands returning. Diagnostic6 reaches an unreturned owner_facts_reusable_by_value call on block2 during the second serialization. The45-second deadline is cumulative, without internal predicate visit counts or per-stage timings. F367 owns that separate provider boundary. Report, target, page, save/reopen and whole A1 success remain unreached. No lower9PASS to public-success promotion is accepted. See `/private/tmp/s961-f366-design-native1/HANDOVER.md:19`, `/private/tmp/s961-f366-design-diagnostic5/HANDOVER.md:21` and `/private/tmp/s961-f366-design-diagnostic6/HANDOVER.md:23`.

## Current applicability and limits

Current canonical sprint/s96.1 has F366 and F367 pending. Expected intake metadata changes were present. The reviewed plan hash is c9b11737eb6ee9ed7d12c90b4beb2c89417aa1334e71d89d674f0ff8a668c79d. All lower source entries in the candidate358 catalog match the current canonical lower files except revision.rs, where canonical retains the pristine781a implementation. The private tree's lower source entries match that frozen catalog exactly. This reconciles the present compared graph, not the entire old Native/Field union. No whole private Native file port is justified.

The design, microscope, risk-routing and voice adapters match their canonical source hashes. The workflow, contract-closure and applicable HLD rules were read. Baseline49 remains a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb.

No Cargo, executable replay, probe, source edit, formatting, remediation or evidence-packet write ran in this review. Dynamic challenges not already present in the authenticated evidence remain UNEXECUTED. In particular actual TLS destruction/init-panic and depth-overflow fallback execution, true-result forced reserve failure, wider owner-shape/public output controls, meaningful compiled mutants, affected strict scoped checks and current claimed implementation microscope remain pending. Their absence is not silently credited as success. The draft already retains them or the applicable qualification boundary, so they are not manufactured findings.

This review does not approve the draft, approve a genuine LOCAL gate, complete F367, satisfy full A1 or replace the later implementation microscope. Provider approval/completion, formal claim, actual public composition, Source/Field/foreign/byte/atomicity controls, HLD work, Native/Python/CLI/Word/schema/hash49/CI/SemVer/F286/RSS/timing and final verification/review remain pending as applicable.

Correctness, contract, panic/resource fallback, OOXML preservation, test provenance and structure checks produced no additional findings. Nitpicks total1. Source and all target/process ownership remain untouched and returned. This audit ends with this report.
