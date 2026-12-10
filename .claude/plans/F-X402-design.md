# F-X402, Qualify cloned-run repeat diagnostic destinations

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none

## Problem

The existing controlled_run_clones_keep_both_physical_property_sources test compares resolved/reopened output with a literal destination that omits a generated canonical Word namespace declaration on the supported italic child. Equal modeled formatting is insufficient to imply equal retained-property records. The current comparator preserves those records and reports their difference at `crates/rdocx/src/comparison.rs:25922`. Original fixture inputs and initial opaque diagnostics are correct. The prospective correction is to the independent repeat destination oracle, not shipping comparison or lower parsing.

Q-S961-INT-1301 is the issue row. Registered test gate is **regression**, size M and dependencies none, verbatim from `docs/hld/14-development-backlog.md:16970`. F402 remains pending and unclaimed until the separate claim step. Approval grants this bounded contract, while implementation and compiler work require their normal lifecycle steps.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, run-property comparison and selected retained shell at lines2363-2369, source-span publication at lines2385-2394, drawing-only declaration-placement equivalence at lines2401-2406.
- `docs/hld/10-bindings-spec.md`, existing comparison diagnostics and revision resolution. No binding behavior changes.
- `docs/hld/12-testing-strategy.md`, regression, round-trip and current-source composition evidence.
- `.claude/plans/F-X386-design.md`, Q183 bounded property composition steps2-8, A4/A11 and public destination amendment at lines488 onward. Keep all F386 final riders.

## Approach

Change only the existing comparison.rs test carrier and the two HLD intent sections below after contract approval/start. No shipping algorithm, parser, helper, API, module, new product file, normalization or error policy changes.

Keep all original five input rows, their original left/right/accepted literals, source-inspection and initial diagnostic expectations unchanged. For the positive repeated comparison only, supply an independently constant complete lexical destination for the opaque Accept case. It retains the original left stamp/opaque payload and includes canonical xmlns:w on the newly inserted italic element. For every other case use the existing properties literal. Keep the existing repeated unwrap, empty diagnostic assertion and before/after zero-revision guards. Word and Character use the same finite property-source mechanism, without borrowing observed output into expected values.

Within the same existing test, separately preserve the old unqualified italic destination as a negative diagnostic control: compare independently constructed qualified-left and unqualified-right opaque italic controls with equal supported formatting. Expect exactly the existing formatting-retained tuple at body/paragraph[0]/content-control[0], zero revisions, unchanged original XML and original left opaque payload. Run this bounded control in Word and Character. It must reject blanket namespace-carrier stripping or diagnostic suppression. This is new test evidence, not claimed current success. Exact call placement and input immutability checks require review before editing.

Discard temporary diagnostic snapshots from the eventual product test diff, keeping their immutable evidence packets. Do not carry the F387 characterization test into the F402 worker. The isolated source copy is diagnostic evidence, not an approved claimed worker or shipping source base.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Positive lexical destination | Existing controlled_run_clones_keep_both_physical_property_sources through Document::compare_with_options | Actual granular cloned control run, compared_run_xml and original unsupported shell | Initial compare, pending save/reopen, Accept/Reject, resolved save/reopen, repeat |
| Required namespace carrier diagnostic | Same test, independent controlled literal pair | Equal supported CT_RPr plus differing retained modeled-attribute carrier | Public compare Result, exact tuple, source preservation and zero revisions |
| Physical carrier retention | Existing lower toggle reader/writer | Namespace attributes are retained attributes, not disposable model bookkeeping | Ordinary read and write, unchanged shipping behavior |
| Bindings and CLI | Existing Native/Python/CLI comparison and resolution contracts | No changed signature, defaults or shipping path | Prior evidence retained with original epoch, final sprint riders remain due |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Public Native API | Existing compare_with_options returns Result<Vec<ComparisonDiagnostic>>, options unchanged. Resolution methods return Result<usize>. No numeric, lifetime, invalidation or SemVer change | F386 contract and comparison.rs:37007 existing test | Existing20 branches and independent2 diagnostic controls |
| Inline controlled run | One Word sdtContent direct Run, one property owner if present. Preserve sentinel and original opaque subtree | comparison.rs:37017 and :37030 | Original literal/model/shape assertions remain |
| Carrier | Namespace-only declaration on modeled italic remains raw carrier at slot4/high-bit occurrence. Do not clear raw vectors | properties.rs:373/:474, run_properties.rs:1338/:1796 | Positive complete lexical destination and negative unqualified destination |
| Unsupported differences | Initial bold/left to italic/right keeps original opaque payload and reports existing diagnostic | F386 A4/A11, comparison.rs:37139 | Original tuple expectations unchanged |
| Errors | Existing unwrap and failure order remain. This story adds no parser/refusal behavior | comparison.rs:37167 | Any unexpected compile/setup/earlier semantic error stops qualification |

## Dependency readiness

Formal dependencies remain none. F386 is integrated at c408eebeff00e7d3d0f6c2db376108d99bd750a1. Root owns its formal LOCAL audit. Relevant original test, modeled/unmodeled predicates and compared_run_xml_impl bodies are byte-identical to that epoch. F385 text-box declaration equivalence is not applicable to this plain-text inline control. No F387 implementation dependency or source-role change is introduced. Recheck actual integrated source and status before claim.

## Independent lexical derivation

Let W be the literal URI http://schemas.openxmlformats.org/wordprocessingml/2006/main. B is `<w:rPr><w:b/></w:rPr>`, E is `<w:rPr/>`, P is `<w:rPr></w:rPr>`, and O is the exact original left opaque bold rPr from row5. I is the independent literal `<w:rPr xmlns:x="urn:left" x:stamp="left"><w:i xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/><x:opaque x:kept="left"/></w:rPr>`.

Derive before execution: the bold-to-absent row removes the current property owner, while Reject restores the original raw prior. The absent-to-bold row has no original property shell, so compose_run_property_source uses the generated whole rPr, not insertion of an extracted modeled child. Empty rows remove bold and preserve the required Empty/paired shape. Only the opaque row removes b while inserting a new i into an existing retained source root. patch_property_source extracts the new child via source_child, which closes its actual canonical Word binding. See comparison.rs:14475-14515, :14531, :14595 and :4103-4183. Reject restores original prior b and does not substitute newly generated i. Namespace declarations placed on the rPr root are scope, not an added attribute on the original b child. Word/Character differ in text alignment units but the single A unit takes the same property publisher, comparison.rs:25535.

The original first four rows' both-mode/both-resolution repeats actually passed before the opaque Word/Accept failure. That observation supports their existing literals but does not replace the preceding source derivation. Opaque Reject and both opaque Character branches remain unvisited. The table is prospective expected contract, never a report of all20 successes.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Original five rows, Word/Character, Accept/Reject | All20 positive repeat calls have zero diagnostics and zero revisions against the complete independent lexical destination table | Native comparison/resolution/reopen | Existing controlled_run_clones_keep_both_physical_property_sources | Full20 actual GREEN pending |
| A2 | Opaque row initial bold/left versus italic/right | Existing retained-formatting diagnostic, exactly one RunPropertyChange, original opaque bytes retained and right opaque absent | Initial cloned owner publication | Same existing test assertions | Existing passed premise retained, current full body pending |
| A3 | Qualified italic/left versus unqualified italic/left | Exactly one existing formatting-retained diagnostic, zero revisions, original XML preserved | Word/Character granular controls | Negative subcases in same test | Actual2 current-source results pending |
| A4 | All original rows | Absence, Empty/model None, paired/model Some, sentinel and property source ownership unchanged through both saves | Lower/Native union | Existing inspect and lifecycle assertions | F386 final installed/schema/Word/hash riders retained |
| A5 | Scope and custody | No shipping changes, no copied actual output as oracle, no diagnostic weakening, source-applicable OLD and final GREEN honestly separated | Review and scoped workflow | Diff/microscope/source evidence | Independent contract approval, microscope and scoped gate due |

## Test matrix

| Original row | Mode | Resolution | Positive repeat property literal | Required local carrier | Current observation |
|---|---|---|---|---|---|
| B to absent | Word | Accept | absent | none | Passed before frontier |
| B to absent | Word | Reject | B | none | Passed before frontier |
| B to absent | Character | Accept | absent | none | Passed before frontier |
| B to absent | Character | Reject | B | none | Passed before frontier |
| absent to B | Word | Accept | B | none on b | Passed before frontier |
| absent to B | Word | Reject | absent | none | Passed before frontier |
| absent to B | Character | Accept | B | none on b | Passed before frontier |
| absent to B | Character | Reject | absent | none | Passed before frontier |
| B to E | Word | Accept | E | none | Passed before frontier |
| B to E | Word | Reject | B | none | Passed before frontier |
| B to E | Character | Accept | E | none | Passed before frontier |
| B to E | Character | Reject | B | none | Passed before frontier |
| B to P | Word | Accept | P | none | Passed before frontier |
| B to P | Word | Reject | B | none | Passed before frontier |
| B to P | Character | Accept | P | none | Passed before frontier |
| B to P | Character | Reject | B | none | Passed before frontier |
| O to edited right opaque italic | Word | Accept | I | canonical local w on i | Actual old literal fails, I unexecuted |
| O to edited right opaque italic | Word | Reject | O | none on b | Unvisited |
| O to edited right opaque italic | Character | Accept | I | canonical local w on i | Unvisited |
| O to edited right opaque italic | Character | Reject | O | none on b | Unvisited |

Two additional same-supported italic namespace-carrier difference controls must retain the exact diagnostic in Word and Character. They reject a green produced by globally ignoring or deleting namespace-bearing carriers. Original input cardinality, literals, modes and lifecycle loops stay unchanged. No unrelated parent contexts, bindings implementations or whole suites are changed by this oracle-only repair.

## Rejected alternatives

- Strip namespace-only raw carriers or clear raw positions: changes shipping preservation/equality policy and hides the negative discriminator.
- Weaken is_empty to accept any diagnostic: abandons the positive no-op oracle.
- Copy actual resolved XML as expected destination: circular oracle.
- Add local w declaration to every original row: changes valid inputs and conflates generated insertion with original-prior restoration.
- Infer Character/Reject success from first Word/Accept snapshot: those branches remain unvisited.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Retained OLD | regression characterization | F402 diagnostic and raw-property packets, original existing body | Actual101 at Word/Accept with old incomplete literal. Not a product RED or successful full matrix |
| Local after approval/start | regression | Existing controlled_run_clones_keep_both_physical_property_sources | All20 positive lifecycle branches and two negative diagnostic controls, exact current catalogue/body/footer |
| Local | sensitivity/review | Revert only corrected repeat literal in disposable scoped fault | Same meaningful namespace-carrier diagnostic detection, not compile failure. Historical exact-applicable101 may suffice by approved bridge |
| Local | scoped gate | Independent microscope, changed-crate scoped checks, fmt/prose/adapters/diff per workflow | No shipping delta, correct oracle and unchanged diagnostic contract |
| Final sprint | integrated acceptance | Consolidated full verification and inherited F386 installed/Word/schema/hash riders | Remain pending, no story-local broad reruns |

Build only the required current rdocx allfeatures lib test artifact once under Root's sequential Rust lane, pinned Rust1.97.1, locked/offline/jobs2, stack8388608 and a unique claimed-tree target. Positive successful Cargo build-finished, exact manifest/target artifact selection, copied artifact/hash, exact catalogue then one body. Stop on first unexpected error before any repair. Prior diagnostic binaries/source snapshots remain immutable actual epochs.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`: Clarify that supported toggle namespace-attribute carriers retain existing source-sensitive diagnostic behavior, without extending drawing-only declaration equivalence to property carriers.
- `docs/hld/12-testing-strategy.md`: State that a projected destination used for no-diagnostic source-sensitive comparison must independently include generated lexical carriers, separately testing supported-value agreement and real retained-source diagnostic differences.

## Risk routing

No shipping parser, serializer, public API, dependency, numeric, rendering, binding, cache or ownership change is proposed. Compatibility/equality assertion routing applies: pin actual Native predicate and lower carrier policy, explicitly separate supported-value agreement from retained-source equality, retain negative discriminator and full lifecycle expectations. Parser/source-preservation concerns inform review and inherited final riders but this test-only diff must not alter those algorithms. Differential-testing guidance applies as composition discipline, not external parity. No external oracle runs per worker. No extra whole-suite, archive, WASM or publication gate is invented for this source-invariant oracle correction.

## Hash harness

Expected unchanged. No product or baseline edit. Final integrated hash harness remains mandatory and due at sprint acceptance.

## Implementation checklist

- [x] Independent contract review closes all20 lexical derivations and the two negative controls.
- [x] Root adopts draft, status/start/claim gates complete separately.
- [x] Preserve genuine old literal mismatch and all runtime/frontier limits.
- [x] Edit existing carrier only, preserving original input rows and all guards.
- [x] Qualify actual complete20 positive branches plus2 negative controls on current claimed source.
- [x] Update the two HLD current-intent sections.
- [x] Independent microscope and scoped verification pass.
- [x] Prepare with final sprint debt explicit, no premature F386/F387 completion credit.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-1301 | F402 A1-A5, F386 current qualification | Adopt oracle-only lexical completion, preserving required namespace-carrier diagnostics and zero-revision guards | Answered by Root on 2026-11-28 under the standing ruling to adopt the INT recommendation. Independent contract pass1 SHA7068c93f4acae78d2ddedef6facd62339627ef3114ec357b040023ff3d734326 is D0/S0/N0. Adopt oracle-only lexical completion and both negative controls. Opaque Reject and Character outcomes remain unvisited |

Contract closure: all original5x2x2 cases enumerated, no new public surface or numeric contract, original lower source behavior unchanged. The qualified literal I is independently derived from source_child namespace closure and changed-slot insertion, not copied from actual-main.xml. A1 still requires real execution to validate the prospective Reject/Character derivation. If any candidate branch differs unexpectedly, stop and report rather than broaden expected values. Root approved this exact bounded contract after the independent clean pass on 2026-11-28. Approval is not a claim, implementation completion or executed acceptance. A3 must observe current publication via main_part_with_body_spans or actual saved/reopened output, never stale package XML.
