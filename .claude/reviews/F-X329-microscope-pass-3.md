# F-X329, all aspects, pass 3

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x329-claude`, branch `work/f-x329-claude`, claim Base 87e1958c. 6 files, 1594 insertions and 39 deletions, the same 6 files as pass 2. `git diff 87e1958c` in the worker hashes to sha256 66e987f1090e3d1344a01e7b3bfe9d681edbfbffedcbae22a1c885a91a23ae14, equal to the custody `pass3/F-X329-impl.diff`. The worker status shows only those 6 files, before and after this pass.

Against pass 2:

- `field.rs` and HLD 10 are unchanged.
- `template.rs` gains the `txbxContent` skip in `holds_field_element` and adds `copied_stories` to the removal list.
- `document.rs` renames the removal helper to `remove_unnamed_template_story` and rewords its doc comment.
- HLD 04 is reworded.
- The test gains 7 legs and the A2 id pins.

The contract is the plan with its INT approval and the INT clarifications for pass 1 (a2b3c903) and pass 2 (16a61e2b), plus the INT's acceptance of the narrower removal scope on condition that HLD 04 states it exactly.

**Verdict**: 0 defects, 1 smell, 1 nitpick

Line numbers below are in the worker tree with the diff applied.

## How this pass ran

Two exports under `/private/tmp/s961-f329-mic3-*`, made by `git archive 87e1958c`. The fix export had the custody diff applied with `git apply`, and its four source and test files match the writer's `pass3/F-X329-impl-shas.txt`. The predecessor export had only the test file applied. Each export had its own target. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, the pinned oracle bin first on `PATH`. All exports, targets, logs and probe sources were removed with `rm -r` afterwards.

Run in this pass:

- **GREEN** on the fix export: 1 passed. All 70 legs equal the writer's `green-run2.log`.
- **RED** on the predecessor export: exit 101, with 60 legs differing from GREEN and 10 equal, as the writer records. My RED differs from the writer's RED only in A13 X5 and A14 X7. Those are the predecessor's per-process hash-order choices, and both differ from GREEN.
- **Probes**: two probe tests on both exports, built from the test's own helpers. They include the package integrity check from pass 2: every internal relationship target exists, every part has a content type, no rels part exists for a missing owner, no override names a missing part, every `sectPr` relationship id resolves, and the result reopens.
- **Format and prose**: `rustfmt --check --edition 2024` on the three changed source files passed. `prose_check.py` on both changed HLD files reported 0 violations.

Recorded evidence consumed without rerunning:

- **Mutants**: `worker-chain.log` records M1 to M19 each exiting 101, with restores. M18 and M19 were diffed against `pass3/impl-files/template.rs`. M18 removes only the `txbxContent` arm, and M19 removes only `.chain(&copied_stories)`. Both logs show `Compiling rdocx`. M18 kills the two "scalar beside a text box field" legs, and M19 kills the five superseded-part legs.
- **Gates**: clippy and fmt exit 0, the hash harness reports "49 entries match", and prose_check reports 0 violations.
- **Controls**: the lib filter passes 93 on both trees. The `regression_test` outcomes are identical. The `integration_test` outcomes from matching exports differ only in the new test, and both share the two environment failures.

Saved-byte changes against pass 2, from the writer's GREEN logs: only `P14 picture loop-only`, `P14 text loop-only` and `A1 logo-only header loop-only` change. Each now saves the two copies without the superseded `header1.xml`, as the pass 2 ruling requires. The A2 legs change only by gaining the `owners` pins. No other existing leg changes.

## Defects

None found.

## Smells

### S1, the HLD 04 sentence ends with a general promise that the narrower scope does not keep
`docs/hld/04-opc-and-packaging.md:2218-2221`

The sentence states the narrower scope correctly: "every header or footer that the range copies replaced, and every copy such as the outer copy of a nested range, is removed with its relationships once no section names it". It matches `template.rs:3119-3130`, which removes `copy_parts` and `copied_stories` that are not in `named`. It then adds "so no saved part keeps raw template tags".

That is a general claim, and on this diff it is false for a header that the expansion did not replace. A probe template relates a header holding `{{ title }} hdr`, and no section names it (outside finding O3 below). It renders 1 and saves `header1.xml` with the raw text `{{ title }} hdr` and its relationship `rId1`, on the fix as on the predecessor. The INT accepted the narrower scope on condition that HLD 04 states it exactly. The purpose clause reaches past that scope.

Suggested fix: limit the clause to the removed parts. For example, end the sentence "... once no section names it, so neither keeps raw template tags in the saved package", or drop the clause.

## Nitpicks

- `docs/hld/04-opc-and-packaging.md:2218-2220` against `crates/rdocx/src/document.rs:53254`. The sentence says a removed part goes "with its relationships". The helper also removes any image part that no remaining relationship reaches, as its doc comment says. The probes show that such images are only ever removed when unreached. Naming the image cleanup in the HLD sentence would make it complete.

## Outside finding, for registration

The INT asked whether a header or footer left unnamed for another reason keeps raw template tags. In the two shapes named, it does not. Both trees refuse instead. A third shape does keep raw tags, on both trees. The predecessor and the fix give identical outcomes in every row below, so none of this is an F-X329 defect.

Reproducers, using the test's `authored`, `range` and `loop_only` helpers. The header paragraph is `<w:p><w:r><w:t xml:space="preserve">{{ title }} hdr</w:t></w:r></w:p>`, and `loop_only` empties the final `w:sectPr` so only the section break in the body names the header:

| ID | Template | Data and route | Base 87e1958c | F-X329 diff |
|---|---|---|---|---|
| O1 | `loop_only(authored(header, None, None, range(false, "")))`, a `{% for item in items %}` range whose item paragraph is followed by the section break | `{"items": [], "title": "TITLE"}`, `render_template_versioned(.., 1)` and `render_template` | `invalid template: template physical owner disappeared during staging`, document unchanged | same |
| O1 footer | as O1 with the tagged paragraph in the footer | same, versioned | same refusal, unchanged | same |
| O1 control | O1 without `loop_only`, the final section also names the header | same | renders 1, `header1.xml` shows `TITLE hdr` | same |
| O2 | `loop_only` of a body `<w:p>body</w:p>`, `{% if show %}`, `<w:p>shown</w:p>`, the section break paragraph, `{% endif %}` | `{"show": false, "title": "TITLE"}`, versioned | `invalid template: template physical owner disappeared during staging`, unchanged | same |
| O2 control | as O2 | `{"show": true, ..}` | renders 1, `TITLE hdr` | same |
| O3 | `authored(header, None, None, range(false, ""))` with every `w:headerReference` removed from `document.xml`, keeping the header relationship | `{"items": ["one"], "title": "TITLE"}`, versioned | renders 1, saved `header1.xml` keeps `{{ title }} hdr` and relationship `rId1` | same |

So a zero-item range, or a false `{% if %}`, that drops the only section naming a tagged header or footer refuses a valid template with an internal-sounding message. The refusals are raised at `crates/rdocx/src/template.rs:2449` and `crates/rdocx/src/document.rs:53178` and `:53488`, without telling the two raises apart. A tagged header that no section names is not a template owner, so its tags are saved raw. Both are older than this story.

## Not found

- **The `txbxContent` skip** (`crates/rdocx/src/template.rs:2384-2419`). The probe, on the formatter route, with copies forced by a `REF Loop` paragraph, gave these results on the fix:

  | Case | Fix |
  |---|---|
  | X1, VML `w:pict/v:shape/v:textbox` box holding `PAGE`, scalar in the outer paragraph | renders 5, each copy `TITLE |1` |
  | X2, VML box holding scalar and `PAGE` | named refusal, unchanged, no callbacks |
  | X3, `mc:AlternateContent`, `wps:txbx` Choice and VML Fallback both holding `PAGE`, scalar outside | renders 5, `TITLE |1|1`, docPr 81 and 82 |
  | X4, both alternates holding scalar and `PAGE` | named refusal |
  | X6, a text box inside a text box, inner holding `PAGE`, outer paragraph holding the scalar | renders 5, docPr 83 to 86 |
  | X6b, the middle box paragraph holding the scalar, inner box holding `PAGE` | renders 5 |
  | X6c, inner box holding scalar and `PAGE` | named refusal |

  Every render passed the integrity check. On the predecessor, X2, X4 and X6c render with one shared header, X4 as `TITLE |1|TITLE |1`. Asymmetric alternates refuse on both trees with the existing `paired alternate text-box topology or accepted text is asymmetric`, before the copy check:
  - X5: Choice holds scalar and `PAGE`, Fallback holds plain text.
  - X5b: Choice holds the scalar only, Fallback holds scalar and `PAGE`.

  `read_to_end` counts nested elements of the same qualified name, which X6 exercises. A malformed `txbxContent` cannot reach this check through a public route, because `item.raw` comes from a parsed part.
- **`remove_unnamed_template_story` with superseded parts** (`crates/rdocx/src/document.rs:53216-53255`, called at `template.rs:3128`). The integrity check was clean on the fix for every case:
  - Y1, `loop-only` whose final section still names `header1.xml` as its even header: `header1.xml` is kept and rendered `TITLE`.
  - Y4, a sibling range without the bookmark whose section break also names `header1.xml`, `loop-only`: kept and named by the sibling's sections.
  - Y5, `loop-only` with first and default headers: both superseded parts are removed with their relationships.
  - Y2, a logo header whose image the body also shows, `loop-only`: `header1.xml` is removed, and both `image1.png`, reached by the body, and `image2.png`, reached by the copies, stay.
  
  `copied_stories` holds only the sources of actual copies. `named` comes from the inventory of every `sectPr` reference of every type. So a part any section names, or a part no copy replaced, is never removed. The predecessor refuses Y2 with the provenance error and renders the rest with shared headers.
- **A2 pins**: `owners ["s0 3 [\"MailMerge1\"]", "s1 4 [\"MailMerge2\"]"]` for the footnote and `["s0 1 ..", "s1 2 .."]` for the comment. `ownership` maps each section's reference id to the marks inside the note or comment with that id, so a swap between copies would now fail.
- **Pass 2 D1, S1 and N1** are closed by the text box legs with M18, the superseded legs with M19, and the A2 pins. N2 is accepted by the ruling.
- **panics, structure and prose**: no `unwrap` or `expect` was added to product code, `read_to_end`'s result is deliberately discarded, no new trait, generic, module, file or feature was added, and both HLD files pass `prose_check.py`.
