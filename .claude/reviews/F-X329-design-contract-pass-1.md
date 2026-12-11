# F-X329 design contract review, pass 1

Independent review of `F-X329-design.md` draft revision 1, sha256 237c7a6aacad9b468af7f8871476592d2e901190d0b7936c62540ad50dff763f, against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass", `.claude/commands/microscope.md` step 4, `CLAUDE.md` and `.claude/WORKFLOW.md`. The reviewer is not the author. Every `plan:N` below is a line of that revision. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1`. Other paths are relative to the canonical root.

## Verdict

Not yet approvable. Three Defects, three Smells, four Nitpicks. The identity state per render, the drawing claim and the confinement to template repeat are sound, and the P14 legs reproduce. The copy mechanism is not. A copied header is formatted with its origin's execution, which fails as soon as a scalar shares a paragraph with a renamed reference, a shape no acceptance row contains. The no-reuse predicate copies headers whose sharing was already correct, which changes correct output and turns at least one correct render into a refusal, so A9's "wrong render to refusal" framing is false. The HLD amendment states the confined rule unconditionally.

## Pin and source verification

- Canonical `sprint/s96.1` HEAD is 5966c8a2 with a clean tree. `git diff --stat 8af7366b 5966c8a2` touches only the four tracker files that register F-X330. `crates/rdocx/src/field.rs` 8b1027df, `template.rs` c0aacb25, `document.rs` 1cea5d93 and `crates/rdocx/tests/integration_test.rs` a244bdbd are equal at both commits and to `DESIGN/logs/base-file-shas.txt` and `DESIGN/proto/*.base.rs`. The pins at plan:9 hold.
- The revision 2 prototype files are `field.f329r2.rs` 4d46c96c, `template.f329.rs` 7c783370 and `document.f329r2.rs` b2c30bfb, as plan:9 says, and `DESIGN/logs/f329r2-restore-check.txt` restores exactly those.
- The recorded mutants reproduce plan:260 on `fx329r2-proto-run1.log`. M1 changes every picture and text P14 and loop-only leg and A9. M2 changes the text legs and A9. M3 changes the body-ref, control and plain legs. M4 changes the picture P14 2 and 3 and loop-only legs. M5 changes both loop-only legs.
- Controls. `f329-base-controls-*.outcomes` and `f329-proto-controls-*.outcomes` are equal line for line (93 lib, 36 integration, 75 regression). The revision 1 integration run fails only `rich_merge_header_and_footer_copies_follow_renamed_bookmarks` (`f329r1-proto-controls-integration.log:41`), and the revision 2 run passes it (`f329-proto-controls-integration.log:41`).
- Every non-template importer caller discards `note_copy_sources` (`building_block.rs:523`, `:581`, `document.rs:40269`, rich merge `field.rs:5558`, each `&mut Vec::new()`), so the header entries the prototype pushes at `field.f329r2.rs:6536` reach only `render_grammar`. `for_template_repeat` is selected only in `template_import_repeated_blocks`. The rule is confined to template repeat.

## Runs made for this pass

One `git archive 5966c8a2` export at `/private/tmp/s961-f320-329-cp1-export`, target `/private/tmp/s961-f320-329-cp1-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. The custody probe `DESIGN/probes/fx329_probe.rs` was copied in as an extra integration binary, with field evaluation errors captured instead of unwrapped, and three tests added. Each ran on the base files and on revision 2, and two extra mutants ran on revision 2. Both paths were removed with `rm -r` at 2026-11-13T15:17:30Z. Every leg is `render_template_versioned` with `items` = `["one", "two"]` unless named otherwise. "Range bookmark" means the range paragraph holds bookmark `Loop` as in P14. "Clean" means the range holds no bookmark.

| Leg | Header content | Predecessor | Revision 2 |
|---|---|---|---|
| X8 | range bookmark, header paragraph `{{ title }}` followed by the P14 REF and anchor | renders 3, shared header, REF dangles | `Oxml(InvalidValue("normalized result exceeds its preflight source work"))`, unchanged |
| Y5 | X8 through legacy `render_template` | renders 3 | the same `Oxml` error |
| X8f | X8 through `render_template_with_formatter` | 3 callbacks, the header one at `Header:/word/header1.xml` | 5 callbacks, all three header ones at `Header:/word/header1.xml`, then the same `Oxml` error |
| Y1 | clean, header block control `w:id="9"` and `{% if items %}` | renders 2, one shared header, no identity repeated anywhere | refuses "expanded owner has unbound source items" |
| Y2 | clean, header control and a `{{ title }}` paragraph | renders 3, one header | renders 5, `header1-merge-1.xml` and `-2.xml` added with control ids 1 and 2 |
| Y6 | clean, header bookmark `HdrMark` and a `{{ title }}` paragraph | renders 3, one header | renders 5, two copies with marks `MailMerge1`, `MailMerge2` |
| Y3 | clean, header REF and anchor to `Title` defined in the body before the range | renders 2, one header, REF `Resolved("Title text")` | renders 2, two header copies added, every REF resolves |
| Z1 | clean range whose paragraph holds a REF to `HdrMark`, header defines `HdrMark` | shared, body REFs `HdrMark` resolve | header copied, body REFs renamed to `MailMerge1`, `MailMerge2`, resolve |
| X2, X3c | range bookmark, header control or bookmark, and `{% if %}` | render 2, shared, body marks `MailMerge1` twice | refuse "unbound source items" |
| X4 | range bookmark, footer with the REF | shared footer, REF dangles | two footer copies, REFs resolve |
| X5 | default and first headers with the REF, `w:titlePg` | shared, REFs dangle | four copies, every in-range REF resolves |
| X6 | the first reference retyped to `even`, `w:evenAndOddHeaders` absent | renders, `evaluate_fields` refuses on `headerFirst1.xml` | renders four copies, `evaluate_fields` refuses on `headerFirst1-merge-1.xml` |
| X7 | X6 with `set_even_and_odd_headers(true)` | renders, REFs dangle | renders, every in-range REF resolves |
| X9 | row range holding bookmark `Row` and a control `w:id="7"` | marks `MailMerge1` twice, control ids 1, 1 | `MailMerge1`, `MailMerge2`, ids 1, 2 |
| X10 | two sibling body ranges with bookmarks `A` and `B` | `MailMerge1` four times | `MailMerge1` to `MailMerge4` |
| M6 | revision 2 with the superseded skip's `!template_programs_scoped(...).any(...)` condition removed (template.rs sha256 1b114baf) | | no plan leg and no pass leg changes |
| M7 | revision 2 with the no-reuse predicate reduced to `!values.reference_names.is_empty()` (field.rs sha256 1424db81) | | no plan leg changes. X1, X2, X3b, X3c, Y1, Y2, Y6 and Z1 return to the predecessor's header sharing, X2, X3c and Y1 render |

## Defects

### D1, a copied header is formatted with its origin's execution and fails when its bytes differ
`DESIGN/F-X329-design.md:163`, `:194`, `:210`, `DESIGN/proto/template.f329.rs:2906-2917`

Approach 3 formats a copied header with `checked_clone` of the origin program's execution (plan:161, :163, prototype `:2915`). The copy's bytes differ from the origin's wherever F-X318 Rule 1 renamed something, which is the purpose of the copy. A header paragraph that holds a scalar tag and a renamed REF or anchor then fails with an internal `Oxml(InvalidValue("normalized result exceeds its preflight source work"))` on versioned, legacy and formatter routes (X8, Y5, X8f), where the predecessor rendered. A header with `{{ ... }}` beside a cross-reference is an ordinary template header. The acceptance fixture (plan:210) gives the header only a REF and an anchor, so no A-ID contains a header scalar at all, and the behaviour contract "Returns n" (plan:194) is also wrong for scalar headers that do render: Y2 and Y6 return 5 where the predecessor returns 3, and the formatter callback count grows with the copies while every copy reports the template part's location (X8f). The plan must specify how a copy's scalars are bound to the copy's own scanned items, state the return count and the formatter location and occurrence order for copies, and add A-IDs for a scalar in the same paragraph as a renamed reference and in a separate paragraph, on all three routes.

### D2, the no-reuse predicate copies headers whose sharing was already correct
`DESIGN/F-X329-design.md:126-150`, `:49`, `:177`, `:226`, `:311`, `DESIGN/proto/field.f329r2.rs:7030-7046`

The predicate refuses reuse for any header or footer holding a bookmark id or name, a comment id, a control id, a drawing id or any reference name. Only references to bookmarks the copy renames need a per-copy part. Plan:49 itself says a header that is the same for every copy is equivalent when shared, which is true of a header holding a control, a bookmark, or a reference to a bookmark outside the range. The consequences contradict three statements of the plan:

- Semver (plan:177) says every changed template "refused or saved repeated identities or dangling references before". Y2, Y6, Y3 and Z1 rendered correctly on the predecessor, with no repeated identity and every reference resolving, and now gain part copies and different return counts.
- A9 (plan:226) and Q-F329-3 (plan:311) say the refusal replaces a wrong render. Y1 rendered correctly on the predecessor and now refuses. X2 and X3c also refuse where the predecessor rendered the header correctly.
- No acceptance row pins any category except `reference_names`. Mutant M7, the predicate reduced to references, leaves every plan leg unchanged and restores the predecessor's correct sharing in X1, X2, X3b, X3c, Y1, Y2, Y6 and Z1. Z1 also shows that a header bookmark referenced from the range body resolves when the header is shared.

Narrow the predicate to what copying must fix, references whose target the copy renames, and justify each further category with a leg that fails without it. If the INT prefers the broad rule, every resulting output change needs its own declared A-ID, and Semver and A9 must be rewritten.

### D3, the HLD 04 amendment states a confined rule unconditionally
`DESIGN/F-X329-design.md:271`

The second HLD bullet changes `docs/hld/04-opc-and-packaging.md:2231` to "relationship-free leaf payloads, excluding headers and footers that hold identities or references". That sentence governs every importer. The rule is confined to template repeat (plan:152, Q-F329-1 B), and `Document::import_fragment` and building blocks keep reusing an equal header that holds a REF, which F-X318 A7 requires (`rich_merge_header_and_footer_copies_follow_renamed_bookmarks`, the control revision 1 broke). Applied as written, the spec would describe behaviour the code does not have. Qualify the exclusion with "in template range expansion", or move it into the first bullet's paragraph at `:2210-2215`.

## Smells

### S1, first and even references and the F-X327 composition are absent
`DESIGN/F-X329-design.md:206`, `:243`

The plan never mentions `w:type="first"`, `w:type="even"`, `w:evenAndOddHeaders` or F-X327. The F-X327 draft names F-X329 and requires whichever lands later to rerun both stories' regressions (`~/rdocx-temp-custody-20261112/s961-f324-f327-design-1/F-X327-design.md:143`), and both stories edit `field.rs`. Per-copy creation is consistent with F-X327's model in my runs: a first reference with `w:titlePg` and an even reference with the setting on each get their own copies whose REFs resolve (X5, X7). With the setting off, the copies are created and the F-X327 refusal moves to `headerFirst1-merge-1.xml` (X6), which F-X327's fix will turn into an ownerless evaluation that keeps stored REF displays. Add a first leg, an even-on leg and an even-off leg whose expectation names the F-X327 order, and add F-X327 to Dependency readiness with the rerun obligation. Footers are claimed "covered by source" (plan:243). X4 shows they work, which is cheap enough to pin as a leg.

### S2, the mutant set leaves two mechanisms and two changed consumers unpinned
`DESIGN/F-X329-design.md:234-243`, `:260`

- M6, the superseded skip without its "no current program owns it" condition, changes no leg. Either a leg can tell the two apart, a template header shared by sections inside and outside the range whose structural edit matters, or the condition and its extra `template_programs_scoped` scan per edit are unnecessary and should go.
- M7, the predicate reduced to references, changes no plan leg (see D2).
- Approach 1 changes row ranges and multiple sibling ranges (X9 and X10 above, repeated `MailMerge1` and control id 1 before, distinct after). Plan:243 dismisses row ranges because they cannot hold a section break, but the identity state reaches them anyway. Add a row-range leg and a two-range leg, which M3 would also have to fail.

### S3, an accepted structural-header refusal is a grammar limit HLD 10 does not state
`DESIGN/F-X329-design.md:268-272`, `docs/hld/10-bindings-spec.md:2915-2917`

HLD 10 says grammar 1 structural controls may live in a header or a footer. Whatever residue of A9 survives D2 refuses a grammar-valid template whenever such a header is copied. If the INT accepts that refusal, HLD impact must add the limit to HLD 10, and the error should be specific to the copied-header case instead of the generic "expanded owner has unbound source items".

## Nitpicks

- `DESIGN/F-X329-design.md:70`. "The prototype diff is `DESIGN/proto/f329-proto.diff`", the revision 1 diff. Revision 2 is `f329r2-proto.diff` (plan:9).
- `DESIGN/logs/f329-proto-shas.txt` records the revision 1 hashes (ee53ce71, dfd245ab) while `f329-proto-controls-*.log` ran on revision 2 (written 14:26 to 14:29, after `fx329r2-proto-run1.log` at 14:25). Record the source hashes of the run that produced the controls.
- `DESIGN/F-X329-design.md:58`, `:224`, `:310`. The revisit condition for W2 is moot. Reason 3 (plan:46) shows that under the HLD 04 contract a shared header cannot resolve for any copy, so W2 cannot reverse the decision. Call A11 informative, not a gate.
- `DESIGN/F-X329-design.md:172`, `:303`, `:312`. The superseded template header left unreferenced is listed as a finding while Q-F329-4 recommends it as design. If A is adopted, pin it in A4 (the part and its relationship remain, no section names it) and drop it from Findings.

## Rulings on the questions put to this pass

1. **F-X318 and F-X327 consistency, confinement.** Per-copy parts follow F-X318 Rule 1: fresh identities, references through the copy's map, distinct drawing ids. F-X318 A7 reuse is preserved, because the policy bit is set only by `for_template_repeat`, and the header entries pushed into `note_copy_sources` are discarded by every other caller. It is consistent with F-X327's layout inclusion rule (X5 to X7), but the plan must say so (S1).
2. **A9.** Not acceptable as drafted, because the predicate makes it refuse renders that were correct (Y1, X2, X3c). After D2 narrows copying to headers whose references must follow a copy, the residue does replace a wrong render. Accepting it then is reasonable with S3's HLD 10 sentence. Rendering it correctly (Q-F329-3 B) should be reconsidered once D1 is fixed, because binding a copy's own scanned items for scalars is most of what replaying its structural blocks needs.
3. **References from outside the range to a bookmark inside it.** A real defect: a template author's REF to an in-range bookmark can never resolve after expansion, on either tree (T4 and the P14 final section). It predates F-X329 and is not its backlog promise, and fixing it is a product rule (which copy keeps the template's name), so it is not a defect of this plan. Under the user's direction that logged findings are fixed in this sprint, register it as an S96.1 F-ID rather than log it, sequenced after F-X329, because it changes A1's final-section expectation.
4. **Mutants.** Incomplete. Add M6 and M7 or the legs that kill them, a scalar-in-copied-header mutant once D1's mechanism exists, and row-range and two-range legs for M3 (S2).
5. **Open questions.**

| ID | Ruling |
|---|---|
| Q-F329-1 | B, confine to template repeat. Evidence: revision 1 broke F-X318 A7, revision 2 does not. |
| Q-F329-2 | A, approve on the section model with W2 and W1 in the F-X322 Word session, recorded as informative (Nitpick 3). |
| Q-F329-3 | Neither as drafted. Narrow the predicate (D2) first. Then A for the residue with S3's HLD 10 sentence, unless D1's fix makes B cheap. |
| Q-F329-4 | A, pinned in A4. |
| Q-F329-5 | B, register an S96.1 F-ID with the user's rule for which copy keeps the template's names, after F-X329. |

## Not found

- Identity state lifetime. One state per `TemplateEvaluation`, `None` in both constructors, taken and restored around each import, dropped with the evaluation on any error. No path catches an import error and continues.
- Drawing ids. Copy `wp:docPr` ids 2 to n+1 and the template header's 1 hold in every picture leg, and M4 fails without the claim.
- Atomicity. Every refusal whose bytes this pass compared (A9, X2, X3c, X8 with the new `Oxml` error, and Y1) leaves the document's saved bytes unchanged.
- Rich merge. `mail_merge_sections_rich` output is equal on both trees (T5), and the 204 control tests keep their outcomes.
- Hash harness. `generate_all_samples.rs` reaches no template, merge or fragment route, and the recorded check on revision 2 matched 49 entries.

Verdict: revise
