# F-X316 design contract review, pass 1

Independent review of `F-X316-design.md` (sha256 9d3a829a, pinned at a8380ff1) against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass". Reviewer is not the author. No builds were run. Evidence read: the draft, `probes/probe_f316*.rs`, `logs/f316-*`, `logs/f316-proto.diff`, `s961-candidate-bugs-1/REPORT.md`, and source at HEAD 96e42fe3.

Binding decisions applied: Q-S961-INT-21 (proper fix, no refusal stopgap) and Q-S961-INT-28 option A (one reopen at the end, moved refusal position accepted).

## Verdict

Not yet approvable. Zero Defects, seven Smells, five Nitpicks. The approach is sound and the pins hold. The revision must record Q-S961-INT-28, declare the collision-dependent refusals that become reachable for later records, close three discrimination gaps (C5, `wp:docPr`, nested closure), extend the F-X314 rerun list and amend the HLD 10 exhaustion sentence.

## Pin and source verification

- HEAD 96e42fe3 differs from a8380ff1 only in `.claude/plans/F-X314-design.md` (+10 lines, clarification 2). F-X298 b6cb26d0 is an ancestor of a8380ff1, so the plan already read post-F-X298 source. Every `field.rs` anchor checked holds at HEAD: `mail_merge_sections` `:5122`, `mail_merge_rich` `:5144`, `mail_merge_sections_rich` `:5190`, `combine_mail_merge_sections` `:5251-5283`, `expand_rich_body` `:5391`, `import_fragment_content_with_state` `:5741`, `remap_rich_body_content` `:7396-7418`, `replace_rich_run` `:8395`, image admission `:8462-8473`, `BodyIdentityRemap` `:14197-14209`, `remap_body_identities` `:14211-14220`, `CT_Body` import `:18`. Fixture helpers at `integration_test.rs:27673`, `:30365`, `:30404`, `:30761`, `:30767`, `:30982`, `:31098` hold.
- Shared staging candidate. Correct. The prototype body mirrors `mail_merge_rich` (`field.rs:5157-5181`) argument for argument, with the candidate, `BodyIdentityState` and formatter hoisted out of the loop. The state is seeded before the template body is taken, as today. During expansion the candidate body stays empty, exactly as in `mail_merge_rich`.
- `remap_rich_body_content` is the right existing remap. It is `remap_body_identities` against the candidate's own `DocumentIdentifiers` (`field.rs:7404-7408`), which removes the detached `identifiers` clone of the predecessor (`:5199-5203`). Every identity in an expanded record is either a template identity (seeded) or allocated through the shared state (fragment import `:6637-6642`, region rows `:5434`), so the shared state has seen every earlier record. Allocated names have the reserved `MailMerge{n}` shape and are recorded in `used_names` (`:14166-14177`).
- Flat refactor. Byte-identical by construction. The flat caller clones the bodies, then `remove(0)`, then the unchanged loop, the same order as `combine_mail_merge_sections` (`:5252-5256`). `flat_mail_merge_output_remains_unchanged_after_rich_merge_is_added` (`regression_test.rs:32935`, assertion at its line 22) byte-pins flat section output and is in the plan's A9 controls.
- Hash claim. Holds. `scripts/hash_harness.py:42-48` and `:319-330` as cited, no example under `crates/*/examples` mentions `mail_merge`, and no binding reaches the method.
- Risk routing. Adequate. The packaging step for "Public API of a published crate" is in the final gate. No other row of `.claude/skills/risk-routing.md:22-44` is triggered.
- A6 (b) behaviour change. In scope. It cannot be kept without new code under the approved approach, it is declared in Semver (`F-X316-design.md:166`) and A6, and HLD states no region-bookmark refusal. No user decision is needed. See N1 for the cause statement.

## Findings

### Defects

None.

### Smells

**S1. Q-F316-1 still open, and a provisional ID.** `F-X316-design.md:150`, `:296`, `:3`. The INT decided it as Q-S961-INT-28 option A. Record the decision ID, mark the row answered, and rewrite the Error order bullet to state the accepted moved position as decided rather than asked. The plan cannot be approved with an open row.

**S2. Error order covers only exhaustion, but other collision-dependent refusals become reachable for later records.** `F-X316-design.md:148-149`. The predecessor imported each record into a fresh template clone, so a fragment part was renamed only when it collided with a template part. Under the shared candidate, every fragment part of record 2 and later collides with the earlier record's copy and takes the rename path (`field.rs:6388-6401`, `-merge-N`). That path holds refusals the predecessor reached only on template collisions: `embeds renamed target` (`field.rs:6427`) and `embeds renamed part name` (`:6440`). The style collision rename and the store id remap (`:6317-6345`) take collision branches the same way. The draft lists only allocation exhaustion as the intended change. Name these collision-dependent refusals as the same class as exhaustion: wrong `Ok` becomes the existing importer error on the later record. Alternatively, show from source that the listed kinds cannot reach them.

**S3. The F-X314 overlap note omits a shared site on the A6 route, and the rerun list is too narrow.** `F-X316-design.md:201`. F-X314's plan also edits `field.rs:14797-14803` at its pin (`.claude/plans/F-X314-design.md:353`, worktree hunk `@@ -14801,3 +14817 @@ fn add_attribute_value_edit`). At HEAD that is `add_attribute_value_edit` (`field.rs:15123-15149`), which `collect_body_reference_edits` calls for every REF `w:instr` rewrite (`:15075`). That is A6 (a)'s REF leg on the `remap_rich_body_content` route. `word_value_attributes` also serves the numbering closure (`w:numId`, F-X314 plan `:158`), which A4 (c) exercises. Name all three shared sites. Extend the second-integrator rerun from A4 (d) to A4 (c), A4 (d) and A6 (a), with the A6 (a) and A8 (c) digest parity re-recorded on the integrated base.

**S4. C5 claims a rejection that no A-ID discriminates.** `F-X316-design.md:232`, `:215`. The rejected variant (remap each later record inside the expansion loop) gives the same A8 (a) outcome, because record 2 fails in expansion before its own remap. It also gives the same two-record A6 (b) names, `MailMerge1, 2, 5, 6`. With three records the observed fixed names are `MailMerge1, 2, 7, 8, 9, 10` with ids 0 to 5 (`logs/f316b-proto-run1.log`, `region-bookmark-only n=3`). The in-loop variant would give `MailMerge1, 2, 5, 6, 9, 10`. Pin the three-record names and ids in A6 (b) and record the in-loop variant as a mutant, or drop the claim from C5.

**S5. A first-record `wp:docPr` renumbering is reported but not explained, and no A-ID asserts drawing id distinctness.** `F-X316-design.md:158`, `:41`. `logs/f316-two-images-diff.txt` shows record 1's `wp:docPr` moving from 1 to 4, after record 2's remap took 3. That contradicts the Approach statement that only later records are remapped (`:140`). Some step after assembly renumbers record 1. The likeliest candidate is the typed identifier work in `prepare_staged_package_in` (`document.rs:30605` onward), which now sees in-expansion reservations the predecessor's reopened record 1 never carried. Name the step and show it cannot collide with template-held drawings. The inventory row promises "distinct ids" with proof A1, A2, A5, but those rows assert only relationships, media parts and colours. Add a leg that every `wp:docPr/@id` in the saved main part is distinct, including the A5 template-held picture.

**S6. Nested fragment closure is unexercised, although that is where renaming is new.** `F-X316-design.md:42`, `:235`. A3 imports a leaf picture, so it never reaches the part-local relationship rewrite of a renamed nested part (`field.rs:6410-6430`), nor the S2 refusals. Public `Document::add_chart` (`document.rs:43737`) authors a chart part with an embedded workbook, a two-level closure. One three-record chart fragment leg would prove that record 2 and later charts resolve to their own workbook under `-merge-N` names. Charts, OLE, diagrams and headers can then stay as shared-route inventory.

**S7. The HLD 10 exhaustion sentence is not amended for later-record exhaustion.** `F-X316-design.md:262`. `docs/hld/10-bindings-spec.md:2809-2811` states the exhaustion error only for "a template whose main relationship id range is exhausted". A7 (a) and (d) add a section-mode failure on a template that is not exhausted, and a second, fragment-prefixed message. The error contract lives in that paragraph. Add one sentence to the HLD impact: in section mode the range is shared across records, and an image or fragment of a later record may exhaust it.

### Nitpicks

**N1.** `F-X316-design.md:31`. The predecessor's region-bookmark refusal is attributed to the detached `identifiers` clone that the final reopen sees. The flat path uses the same detached clone (`field.rs:5126-5137`) and merges top-level bookmarks correctly (`f316b-base-run1.log`, `mark-only`), and the sentence concedes the step was not isolated. Label it a hypothesis. The fixed route does not depend on it.

**N2.** `F-X316-design.md:262`. The HLD 10 replacement says each record's parts "keep their own relationship ids and part names". Later records receive new ids and names (`rId2`, `image1-merge-1.png`). Say "receive distinct relationship ids and part names".

**N3.** `F-X316-design.md:214`. The A5 setup does not fix document order. The probe inserts the field before the yellow picture (`probes/probe_f316.rs:223-226` through `template_from`), so the observed order is merged then held (`f316-proto-run4.log`, `F316 held`). `fx265_shown_colours` is order-sensitive, so state the order in the row.

**N4.** `F-X316-design.md:253`. M1 will plausibly also turn A5 and A1 RED through repeated template ids at the combined reopen. Say "RED in at least" so a broader failure is not read as a deviation.

**N5.** `F-X316-design.md:235`. Named `MailMergeData.sources` regions (`field.rs:2721`) are a placement axis not listed under Omitted axes. They reach the same `expand_rich_body` route. Add them there.

## Closure check summary

- Promised operations: one public entry point, unchanged signature, A-IDs present. Error order and atomicity: atomicity holds by construction and by template-byte assertions. Order is complete only after S1 and S2.
- Part-kind inventory: complete by name and route. Proof is adequate after S5 and S6.
- Mutants M1 to M5 are well aimed. M3's prediction (RED only in A6 (b)) is consistent with the state seeding in `field.rs:14102-14146`. A mutant for C5 is missing (S4).
- Dependency readiness: F-X315 is still `in-progress` (`docs/sprints/BACKLOG.md:897`, `docs/sprints/CURRENT_SPRINT.md:55`), and the plan correctly blocks the claim on it.
