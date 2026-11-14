# F-X329, all aspects, pass 2

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x329-claude`, branch `work/f-x329-claude`, claim Base 87e1958c. 6 files, 1451 insertions and 39 deletions: `crates/rdocx/src/document.rs` (99 lines changed), `crates/rdocx/src/field.rs` (116), `crates/rdocx/src/template.rs` (228), `crates/rdocx/tests/integration_test.rs` (1030), `docs/hld/04-opc-and-packaging.md` (13) and `docs/hld/10-bindings-spec.md` (4). `git diff 87e1958c` in the worker hashes to sha256 00cefe7aa6cf9b8751b1a086f939fb436405537dec63bb9b37cd7bef4ec3084e, equal to the custody `pass2/F-X329-impl.diff`. The worker status shows only those 6 files, before and after this pass. Against pass 1, `field.rs` and HLD 10 are unchanged. The contract is `.claude/plans/F-X329-design.md` revision 4, its INT approval, and the "INT clarification, microscope pass 1 scope" ruling in the canonical plan at a2b3c903.

**Verdict**: 1 defect, 1 smell, 2 nitpicks

Line numbers below are in the worker tree with the diff applied.

## How this pass ran

Two exports under `/private/tmp/s961-f329-mic2-*`, made by `git archive 87e1958c`. The fix export had the custody diff applied with `git apply`. Its three source files and the test file match the writer's `pass2/F-X329-impl-shas.txt`. The predecessor export had only the test file applied. Each export had its own target. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, the pinned oracle bin first on `PATH`. All exports, targets, logs and probe sources were removed with `rm -r` afterwards.

Run in this pass:

- **GREEN** on the fix export: 1 passed. All 63 legs equal the writer's `green-run2.log` line for line.
- **RED** on the predecessor export: exit 101 at `integration_test.rs:35634`, with 53 legs differing from GREEN and 10 equal, as the writer records. My RED differs from the writer's RED only in A14 X6, A14 X7 and the four A19 runs. These are the predecessor's per-process hash-order choices that A19 describes, and every one of them differs from GREEN.
- **Probe test** on both exports, built from the test's own helpers. It adds a package integrity check: every internal relationship target exists, every part has a content type, no rels part exists for a missing owner, no override names a missing part, every `sectPr` relationship id resolves, and the result reopens.
- **One counterfactual** on the fix: the copy check call at `template.rs:2998` was disabled, the probe rerun, and `template.rs` restored and verified at 2a1702f6.
- **Format and prose**: `rustfmt --check --edition 2024` on the three changed source files passed. `prose_check.py` on both changed HLD files reported 0 violations.

Recorded evidence consumed without rerunning:

- **Mutants**: `worker-chain.log` records M1 to M17 each exiting 101, with a verified restore after each. M14 to M17 were diffed against `pass2/impl-files`, and each makes exactly the one change its name says. Their logs show `Compiling rdocx`, and their kill sets are as the INT ruling requires.
- **Gates**: clippy and fmt exit 0, and the hash harness reports "49 entries match".
- **Controls**: the lib filter passes 93 on both trees. The whole `integration_test` outcomes, now from matching `git archive` exports, differ only in the new test, and both exports share the two environment failures. The `regression_test` outcomes are identical.

## Defects

### D1, a scalar beside a text box that holds a field is refused, though the copy renders correctly without the check
`crates/rdocx/src/template.rs:2382-2414`, called through `:2358-2375` at `:2998`

`holds_scalar_beside_field` pairs an item's own scalars with `holds_field_element(&item.raw, ..)`. The paragraph's `raw` includes every nested `w:txbxContent`, but the scalars of that paragraph exclude text box content, which is a child program. So a field inside a text box is attributed to the paragraph that anchors the box.

Observed, `items` = `["one", "two"]`, copy forced by a `REF Loop` paragraph. The header paragraph holds `{{ title }}` and a run whose text box paragraph holds a `PAGE` simple field:

| Tree | Outcome |
|---|---|
| Fix | `invalid template: a copied header or footer paragraph holds a scalar beside a field`, unchanged, no callbacks |
| Fix with the call at `:2998` disabled | renders 5 on the formatter route. Each copy shows `TITLE` and keeps its `PAGE` result `1`, with text box docPr ids 71 and 72, and resolves its own REF (`MailMerge1` to `one`, `MailMerge2` to `two`). Integrity check clean |
| Predecessor | renders 3, one shared header, REF dangling |
| Fix, mirror case (`PAGE` in the paragraph, `{{ title }}` in its text box) | renders 5, each copy `1|TITLE`, integrity check clean |

No paragraph in this template holds both a scalar and a field. The HLD 10 sentence promises a refusal only "when one of its paragraphs holds both a scalar tag and a field instruction or simple field". The INT ruling for D1 speaks of a scalar beside a field "in" a paragraph at any depth. Here a template that renders correctly is refused. Anchoring a text box with the page number in a header is a common layout.

Suggested fix: in `holds_field_element`, skip the subtree of each Word `txbxContent`, since the recursion already checks those paragraphs as child programs. This mirrors how the paragraph's replaceable texts exclude them. Add both text box legs on the versioned and formatter routes, expecting renders, plus a mutant that restores the whole-`raw` scan and fails them. A scalar and a field inside the same text box paragraph should still refuse through the child program.

## Smells

### S1, a superseded template header or footer still holds raw template tags after a `loop-only` expansion
`crates/rdocx/src/template.rs:3110-3119`, `docs/hld/04-opc-and-packaging.md:2218-2219`

The S2 remedy removes only copies (`copy_parts`). The template part that only the range's section break named is left in the package with its relationship, as A4 and Q-F329-4 decide. Those decisions were made on legs whose superseded header held no scalar. With a scalar, the left-over part keeps unrendered tags, which is the hazard the INT ruling removed for copies.

Observed, nested ranges, final section `<w:sectPr/>`, header `REF Loop` and footer `<w:p>{{ title }}</w:p><w:p>REF Loop</w:p>`:

- **Fix**: renders 6. Each named footer copy shows `TITLE`, and every copy REF resolves.
- **The left-over footer**: `footer1.xml` stays with text `{{ title }} |ref|jump` and relationship `rId2`, and no section names it. `header1.xml` stays the same way as `rId1`.
- **Predecessor**: renders 4, with the shared `footer1.xml` named by every section and rendered as `TITLE`.

The integrity check is clean, so nothing dangles. But the saved package now carries a related part with raw `{{ title }}` that the predecessor rendered. No leg covers a superseded template part that holds a scalar.

Suggested fix, for the INT to choose:

- Remove a superseded template part that no section names after expansion with the same `remove_unnamed_template_story_copy`, and say so in the HLD 04 sentence.
- Or extend A4 and Q-F329-4 to state that its tags stay raw, and add the leg.

## Nitpicks

- `crates/rdocx/tests/integration_test.rs:35120-35210`, the A2 footnote and comment legs pin distinct names (`footnotes.xml` marks `NoteLoop`, `MailMerge1`, `MailMerge2`) but not which copy owns which. Every note copy reads `nm` and every comment copy `cm`, so `REF MailMerge1 => Resolved("nm")` would read the same if the names were swapped between copies. The fixed text is forced by the separate `{{ item }}` gap below. Pinning ownership by id would close this: section k's body `w:footnoteReference w:id` equals the `w:id` of the footnote that holds `MailMergek`, and likewise for the comment range.
- `crates/rdocx/src/template.rs:3110-3119`, removing unnamed copies leaves gaps in the drawing ids of the copies that stay. A nested logo-only header saves docPr `3`, `4` and `6` in the named copies and `1` in the template header. The ids are unique. This is the same shape as the accepted N3 gaps and is recorded only for completeness.

## Footnote `{{ item }}`, the INT's question

The writer's note is accurate, and the refusal comes before this story. On the predecessor export, a footnote inside a range holding `note {{ item }}` refuses `invalid template: missing template path`, unchanged. It does so with no header reference at all, with a header REF that forces copies, and with no section break in the range. The fix gives the same refusal in all three variants. The same footnote holding `{{ title }}` renders 5 on both trees.

The cause is that every program, notes included, is evaluated once in the root scope (`template.rs:2771-2781`, `&mut Vec::new()` scopes, and `:2711` at the Base). A copied note replays its origin's execution (`template.rs:2907`, `:2817` at the Base), so a loop variable never reaches a note. This is a separate gap in note templating inside ranges, not a defect of F-X329. It is worth its own F-ID, and the A2 legs can then pin ownership by text.

## Not found

- **`remove_unnamed_template_story_copy`** (`crates/rdocx/src/document.rs:53216-53254`). The probe integrity check found no problem on the fix in any of these:
  - nested ranges with a default and a first header, both referencing `Loop`
  - the same with the first retyped even, setting off and setting on
  - a nested logo-only header, versioned and `loop-only`
  - the P14 picture header nested, versioned and `loop-only`
  - a nested header and footer, formatter and `loop-only`
  
  In each, the unnamed outer copies are gone with their `document.xml` relationships, their rels parts and their content type overrides. Every `sectPr` reference resolves, every remaining image relationship reaches a part, and the shared `/word/media/image1.png` stays because the named copies still reach it. Unnamed is decided against the expanded program inventory. `related_story_sources` builds that inventory from every header and footer reference of every `sectPr`, so a part that any section names, of any type, is never in `unnamed`.
- **D1 of pass 1**: on GREEN, the header table cell, footer table cell and header block control legs refuse by name on both routes, with `unchanged true` and `calls []`. The no-field table cell renders 5. M17 kills exactly those six legs.
- **S1 of pass 1**: the HLD 04 sentence states the rule in `equivalent_fragment_leaf_part`, which shares a part only when it is relationship-free and references no renamed bookmark. The logo-only legs show docPr `2` and `3` in the copies and `1` in the template header.
- **S2 and S3 of pass 1**, closed by the A4 nested legs with M14, and the A2 footnote and comment legs with M15 and M16.
- **N1 of pass 1**: the matching exports remove the environmental difference.
- **N2 of pass 1**: the writer's invariant arguments hold on the paths examined. The importer records a copy only from a header or footer relationship of the selected content's sections, every such part is a program in `story_origins`, and nested sources are registered earlier in the same batch. No probe in this pass reached either message, including nested, first, even, footer and logo variants.
- **correctness** of the rest: header text boxes holding a scalar render per copy, with formatter locations `TextBox:/word/header1-merge-N.xml`. The `field.rs` and HLD 10 hunks are unchanged from pass 1.
- **panics**: `holds_scalar_beside_field` uses `get` for `scalars` and `children`. No `unwrap` or `expect` was added to product code.
- **structure**: one new `pub(crate)` method and two private functions, no new trait, generic, module, file or feature. The removal reuses the existing `remove_unreachable_image_parts` and identifier retirement helpers.
- **prose**: both HLD files pass `prose_check.py`.
