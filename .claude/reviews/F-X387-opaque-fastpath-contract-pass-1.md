# F-X387, opaque fast-path contract, pass 1

**Reviewed**: Independent contract review of the 69-line direction in `.claude/scratch/F-X387-opaque-fastpath-direction1-20261130/HANDOVER.md`, against immutable Source22. This is a proposed repair review, not an applied diff review.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Custody and scope

Canonical checkout is clean `sprint/s96.1` at `c268196fa1d0070af45a56a1d9e2de51e4aad7e2`. F-X387 remains in-progress in CURRENT_SPRINT and BACKLOG. Read AGENTS.md, CLAUDE.md, the canonical workflow, microscope and design commands, the generated microscope adapter and the relevant approved plan contracts.

Authenticated SHA-256 pins:

- Sole approved plan: `6d0c58a3121eb886c1646f1148d80232671d23f288c0467ce98cd33375fd6e27`.
- Proposed direction: `7f86c2709d37b9fc5fd2954618dad07ae596def135170f586090650901770207`.
- `.claude/scratch/F-X387-Source22-taken-key-witness-source1-20261130/comparison.AFTER.rs`: `b3a7567c8f0d70018f48dfce79e7ad4ec604e157a1aadce60d8c769f531e7ee9`.
- Source22 execution manifest: `5e34c08310208f07c93331400c592d3977a1e291eb8ce63a487df5650427c243`.
- Source22 execution handover: `f571be588881f9da1d30dbf955c26f14fd321c8af2cfc4abf98837cfde472984`.

All source citations below refer to that immutable `comparison.AFTER.rs`, abbreviated `Source22`. No live worker source, held worktree, Cargo, runtime or target probe was used. The Mixed repair is excluded. The direction author identifies their prior remediation authorship at HANDOVER.md:3. This review is an independent assessment of their proposal.

## Defects

None found in the bounded proposed repair.

## Smells

None found in the bounded proposed repair.

## Nitpicks

None.

## Contract assessment

The causal account matches the sealed observation. Source22's body alignment computes Field dispatch and permits its exact-source exception only after paired physical bytes and required external bindings qualify, at Source22:21354. The paragraph return at Source22:26134 can then bypass that dispatch using coalesced equality and an empty outer `field_policy_origins` vector. Its Field facts are the legacy projection returned at Source22:21023, captured after `source_without_text_properties` at Source22:19929. These facts do not prove retained display-property equality. The sealed execution handover's opaque-only section records TAKEN1 followed by TAKEN3, handoffs 0/0 and no policy. It does not claim the later two returns executed.

The proposed publication veto at HANDOVER.md:21 belongs in the shared paragraph consumer. All five production routes reach it: body at Source22:24189, aligned cell at Source22:32506, ordinary cell at Source22:32920, control paragraph at Source22:33673 and tracked cached result at Source22:36778. Keeping the generic coalesced predicate unchanged preserves its distinct held-owner role. The second typed paragraph return at Source22:26182 also needs the veto because the paragraph source channel alone is not a complete retained Field-result proof.

The later Field no-op at Source22:35205 has the same weak legacy operand. The proposed Option-presence veto at HANDOVER.md:23 correctly treats `Some(empty)` as captured metadata, rather than confusing it with `None`. Two genuinely absent Options retain the old same-instruction, same-form, typed-equal no-op. One present Option is sufficient to deny that shortcut. A failed raw selector must not restore legacy permission. This changes eligibility only. It does not establish source correspondence or authorize an OriginalCurrent policy record.

The existing raw selector at Source22:18190 still checks the actual occurrence, requested role, parser arena/owner, producer completeness, physical part/hash, shared projection identity and complete forward raw input coverage. The tracked route at Source22:36416 still requires both actual outer occurrences, prepares the real result owners, derives their scoped framing, captures both roles and forwards only successful inner policy and diagnostics. Keeping these paths intact, as required at HANDOVER.md:25, is the correct authority boundary.

## Helper effects, ordering and positive paths

`paragraph_contains_fields` at Source22:13909 invokes `SourceMetadata::paragraph` with an empty SourceSnapshots. Its run walk at Source22:13659 marks nonignored Field values and inspects stored run content. It never calls a cached Field getter or recursively prepares a cached Field owner. Source lookups cannot reach root/content XML parsing because the supplied maps are empty. The control walk at Source22:13868 likewise skips its XML parser block when no captured control exists. No retained facts or provenance are created on this path.

The classification still performs real work. It visits run content, scans text scalars through `normalized_content_width`, and repeatedly examines control-boundary predicates in paragraph/table/row traversal. Applied instrumentation must observe attempted predicate examinations as well as reached children, including ignored and no-Field partners. Reusing one local classification result across the two paragraph candidates avoids a duplicate traversal. Evaluate it only after the preexisting candidate operands qualify, including available publication source. Keep the textbox proof first and retain bookmark checking at its existing position. No cached parser/model allocation should be attributed to this empty-snapshot classifier, and no Source credit follows from it.

Borrowing the existing Field fact Options introduces no XML, Arc, map or vector copy. Reduce them to the needed decision before mutable tracked publication. Both `field_xml_observed` Results at Source22:35183 and Source22:35187, form parsing and effective-instruction comparison remain before raw-carrier selection. The proposal preserves that order. Newly reached carrier recipe copies, result-owner preparation, source framing, capture and policy work remain real executed costs. HANDOVER.md:53 requires observation at their actual producers rather than a larger allowance.

Checked the separately qualified shortcuts. The body exact-source exception remains valid. Bookmark no-op rejects nontext direct runs and reached nonignored Fields at Source22:24701. Textbox identity no-op at Source22:25955 retains actual root/run membership and full captured bytes outside its two authenticated identifier ranges. A retained property difference cannot hide in those identifier cuts. Existing granular and complex paragraph shortcuts already reject nonignored Fields at Source22:26547 and Source22:29392. Tables, rows and cells retain their structural/property checks and recursive publishers. Control direct runs dispatch Fields before the ordinary same-signature run return at Source22:33722.

Ignored Fields retain `field_xml(original_field)` at Source22:34962. The explicit both-ignore paragraph return at Source22:26167 stays available. Ordinary source-less pairs retain the absence-based legacy Field outcome and acquire no dummy source record. The two existing direct `compare_field_xml` tests at Source22:61676 and Source22:63575 actually prepare source frames, so an actual None/None direct partner remains necessary. The proposal already requests that partner at HANDOVER.md:61.

The proposed changes leave simple/complex dispatch, before/after Field wrappers, fldData checks, selected ranges, rollback and success-only diagnostic forwarding intact. They introduce no new public API, structure, grammar, namespace rule or persistent state.

## Discriminating evidence still required

HANDOVER.md:59 through :65 retain the necessary validation scope. The applied patch must distinguish:

- Captured unchanged opaque Fields, opaque-only display differences, supported-only and combined differences, while preserving the original family2/family3 ordinal2 public inputs and exact existing lifecycle assertions.
- Absent/absent versus present-empty or one-sided capture, incompatible role/constructor/arena/range and incomplete receipts. Presence must only veto, never create a successful pairing.
- Direct Fields, Fields in modeled controls/cells and a genuinely tracked nested cached Field, so an empty outer policy vector cannot stand in for classification.
- The exact-source body and unequal-ID textbox positives, a textbox retained-property negative, qualified namespace aliases and foreign lookalikes, ignored Fields and both-ignore behavior.
- Real classifier visits and newly executed writer/carrier/result work, old writer/parser first errors, failed-child policy/diagnostic rollback and unchanged held inputs.

Restoring either paragraph shortcut or the captured-Field typed shortcut must fail its own directed discriminator. Healthy no-change cases must still create zero actual revisions. Opaque-only success must arise from actual paired OriginalCurrent policy and its earned diagnostic, with original opaque bytes preserved through save/reopen and both destinations.

## Not found and limits

No additional defect was found in correctness, shared-publisher coverage, contract, panics, OOXML, test direction or structure within this proposal. This approves the bounded direction for reconciliation and subsequent applied review. It supplies no implementation GREEN, resource qualification, Source grant, Mixed-fix assessment, LOCAL completion or final acceptance. All named whole27, original14, 2134/A1-A12, protected44/Q195, later11, installed, HLD, union, sensitivity, scoped/LOCAL and final gates remain due. Source22/21 temporary witnesses still require their exact guarded removals at the stated boundary.
