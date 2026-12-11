# F-X319, Keep region row fragment note and comment references in rich mail merge

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X316
**Test gate**: regression

Draft revision 2 of 2026-11-13, written under `/design F-X319 --draft`. The user chose under Q-S961-INT-32 to fix this defect in S96.1. It is registered at `docs/hld/14-development-backlog.md:9440-9448`. Revision 1 is kept as `DESIGN/F-X319-design.rev1.md` (sha256 9bc7e681) and revision 1.1 as `DESIGN/F-X319-design.rev1.1.md` (sha256 e03bf2a8).

Revision 2 answers design contract pass 1 (`DESIGN/F-X319-design-contract-pass-1.md`, sha256 0a72778f, 2 defects, 4 smells, 8 nitpicks) by finding ID:

| Finding | Where answered | How |
|---|---|---|
| D1 | A5, Test plan N4 | A5 adds a template comment on the region paragraph naming `Item`. Mutant N4 drops only the comment exclusion and is RED only in A5's held comment |
| D2 | Header, Open questions | Both answers cite the canonical record at e430ac35, `docs/sprints/CURRENT_SPRINT.md:325` |
| S1 | The choice | The pre-expansion remap was prototyped. It keeps flat region names, changes fragment row, nested region and region picture identities, and the A6 (b) and "fragment or not" claims are withdrawn |
| S2 | Acceptance criteria | A1 to A4 assert `own`: each reference names the bookmark whose text carries its own row's tag |
| S3 | Why each part is needed, HLD impact | The exclusion is stated as the Q-F319-1 no-behaviour-change policy. The HLD 04 sentence keeps only the imported-companion rule |
| S4 | Evidence, A6, Test plan | Mutants N1 to N4 and the A6 digest parity ran on the F-X319-alone prototype. The combined results are kept as extra evidence |
| N1 | A5 | The setup closes `Item` with `w:bookmarkEnd`, and the held entries' expected references are stated |
| N2 | The product change | The whole revised doc comment is given, reflowed |
| N3 | Cost | The per-row pass for every row the remap renamed, and the zero-row helper call, are stated |
| N4 | A7 | A zero-row region control in both modes |
| N5 | The product change | The helper stays. F-X318 makes the section-mode computation its second caller |
| N6 | HLD impact | A corrected backlog title is proposed for the INT |
| N7 | Acceptance criteria | The test's expected size is stated |
| N8 | Semver, Behavior contracts | The benign rename of a fragment note naming a template region bookmark is named |

Pins: canonical `sprint/s96.1` at 695c76c1. Between f5724b85 and 695c76c1 only `.claude/plans/` files, `docs/hld/14-development-backlog.md` and the sprint trackers changed, and no `crates/` file. `crates/rdocx/src/field.rs` (sha256 b38a6324) and `crates/rdocx/tests/integration_test.rs` are as the F-X316 behaviour commit 2b1283d0 left them, so every product and test line cited below holds at 695c76c1.

Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f318-f319-design-1` (called `DESIGN` below). The probe is `DESIGN/probes/f318_f319_probe.rs`, run as an extra integration binary in each export only. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` throughout.

- Revision 1 evidence: one `git archive f5724b85` export with its own target. Predecessor `DESIGN/logs/base-run1.log` to `base-run4.log`, F-X319 prototype `f319-proto-run1.log` and `run2.log`.
- Revision 2 evidence: one `git archive 38ba5ee8` export with its own target, whose sources equal 695c76c1. Each run's `field.rs` and `document.rs` sha256 is in its `.sha.txt` file.
  - Predecessor (`field.rs` b38a6324): `DESIGN/logs/rev2-base-run2.log`.
  - F-X319 alone (`field.rs` 15ec493f, `document.rs` unchanged 8740d3bc): `DESIGN/logs/f319-alone-run3.log`, mutants `f319-alone-mutant-A-N{1,2,3,4}-*.log`, controls `f319-alone-existing-*.log`.
  - The pre-expansion variant (`field.rs` 233d3f15, `DESIGN/proto/s1-pre-expansion-variant.diff`): `DESIGN/logs/s1-variant-run1.log` and `s1-variant-f316-test.log`.
  - Combined with F-X318 revision 2, extra evidence only: `DESIGN/logs/rev2-proto-run4.log`, `rev2-mutant-N4c-*.log`, `rev2-mutant-N{1,2,3}-*.log`, `rev2-fixed-existing-*.log`.
- The prototype is `DESIGN/proto/f319-proto.diff` (33 changed lines, result `DESIGN/proto/field.f319.rs`, sha256 15ec493f), clippy and rustfmt clean (`DESIGN/logs/f319-proto-clippy-run2.log`). It is evidence only and is not a product change. Every export and target was removed with `rm -r` after its runs (`DESIGN/logs/cleanup.txt`).

Approved by the claude INT on 2026-11-13 after design contract passes 1 (`.claude/reviews/F-X319-design-contract-pass-1.md`, 2 defects, 4 smells, 8 nitpicks) and 2 (`-pass-2.md`, sha256 ecb45043, 0 defects, 0 smells, 4 nitpicks). Revision 2 (sha256 08983ec8) is pinned at 695c76c1. Pass 2 nitpicks applied here. The implementation takes its doc comment from this plan, not from the prototype. The Q-F319-1 policy covers held comments as well as held notes. The story is retitled at approval to "Keep region row fragment note and comment references in rich mail merge", and the commit subject follows that title. Evidence labels use the probe leg names. The claim waits for F-X316 to be done or covered by its provider checkpoint.

## Problem

`expand_rich_body` (`crates/rdocx/src/field.rs:5433-5515`) expands a body region row by row. For each row it expands the region's template slice (`:5464-5475`). A field-only paragraph whose value is a fragment is imported there through `import_rich_fragment` (`:5490-5496`, `:5544-5562`). The importer gives the fragment's bookmarks fresh names from the shared `BodyIdentityState` and applies the same map to the fragment's note and comment copies (`identity_xml` and `remap_fragment_xml_identities`, `:6662-6684`, the comment patch `:6685-6702`, the note patch `:6869-6876`). The region branch then calls `remap_rich_body_content(document, &mut child_content, identity_state)?` on the whole row (`:5476`). That renames every bookmark in the row's body a second time and rewrites REF fields and `w:anchor` in the body only (`remap_rich_body_content`, `:7433-7455`, through `remap_body_identities`, `:14521-14530`). The returned `BodyIdentityRemap` is discarded. The note and comment entries the row imported keep the import-time names, which no longer exist anywhere in the document.

The F-X316 microscope cited the call as `field.rs:5460` at its pass 1 base (`~/rdocx-temp-custody-20261112/s961-f316-impl-1/reviews/F-X316-microscope-pass-1.md:28`). That pin is historical. At 695c76c1 the call is `:5476`.

Reproduced on the predecessor (`DESIGN/logs/base-run2.log`, R legs, and `rev2-base-run2.log`, O legs). The template is `TableStart:Items`, a `Body` field paragraph, `TableEnd:Items`. Each row's `Body` is a fragment whose body holds bookmark `Target` and whose footnote and comment each hold `REF Target \h` and `<w:hyperlink w:anchor="Target">`, as the F-X316 A6 (c) fragment.

| Case | Body bookmarks | Note and comment references |
|---|---|---|
| Two records of two rows, `mail_merge_rich`, each output | `MailMerge2`, `MailMerge4` | every reference dangling, `MailMerge1` and `MailMerge3` |
| Same, `mail_merge_sections_rich` | `MailMerge2`, `MailMerge4`, `MailMerge9`, `MailMerge10` | section 1 `MailMerge1`, `MailMerge3`, section 2 `MailMerge5`, `MailMerge7`, all dangling |
| One record, one row, both modes | `MailMerge2` | `MailMerge1`, dangling |
| `Groups` region around `Items`, two records of two groups of two rows | rich `MailMerge5`, `6`, `11`, `12` | `MailMerge1`, `3`, `7`, `9`, all dangling |

The first row is affected as well, so a single-row merge is enough. Nesting compounds the renames. It is not a regression of this sprint: the F-X316 predecessor has the same call and F-X316 did not change it. No binding reaches rich merge (`grep -rln "mail_merge_rich\|mail_merge_sections_rich" crates/rdocx-py crates/rdocx-wasm crates/rdocx-cli` finds nothing), so the defect is Native only.

Row regions inside tables are not affected. `expand_rich_rows` remaps each row through `remap_rich_rows` (`:8913`, `:7709-7730`), but a fragment value is imported only from a field-only body paragraph (`:5490-5496`). A fragment field in a table cell or content control is refused, `rich mail merge fragment field {field_name} must own its whole paragraph` (`:8788-8792`). Table row regions therefore never hold imported notes or comments.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, "Stored-package validation and damaged-input refusal", the rich merge paragraph at lines 2174 to 2198, in particular "each repeated region or fragment occurrence receives fresh document identities before insertion" (`:2183-2184`) and "REF fields and anchors in the notes and comments they imported follow those renamed bookmarks" (`:2191-2193`).
- `docs/hld/10-bindings-spec.md`, "Native Word facade stability", the rich merge paragraph at lines 2849 to 2872, "Whole-block merge fields define nested paragraph and row regions." (`:2855-2856`).
- `docs/hld/14-development-backlog.md`, F-X319, lines 9440 to 9448.

## Approach

### The choice

The backlog allows either "apply the remap to the record's companions, as F-X316 does for sections, or rename once". This plan applies the remap to the row's companions. Only `crates/rdocx/src/field.rs` changes. The chosen fix keeps every body byte of every region merge. Each way to rename once was considered against the actual code:

- Skip the second remap for imported items only. `remap_body_identities` is keyed by value over the whole content it receives. A template bookmark may start in a paragraph before the fragment field and end in one after it (the field paragraph itself must hold no bookmark marker, `whole_paragraph_fragment`, `:5517-5531`). Remapping the template items apart from the imported ones gives the two halves different fresh ids and breaks the pair.
- Exclude import-allocated names from the second remap. `BodyIdentityState` (`:14402-14409`) does not record who allocated a name, and the same question applies to bookmark ids, control ids and drawing ids. Recording it is new state threaded through every allocation.
- Import without renaming and let the region remap rename once. The region remap is keyed by value, so a fragment bookmark with the same name as a template bookmark in the row would merge into one map entry.
- Remap the template slice before each row expands, and drop the remap after it. This is a correct rename once, and it was prototyped (`DESIGN/proto/s1-pre-expansion-variant.diff`). It resolves every note and comment reference (`DESIGN/logs/s1-variant-run1.log`, O legs all `own`) and leaves template-held entries unchanged. A flat region without a fragment keeps its names: the F-X316 test, which pins A6 (b)'s region bookmark names, passes on the variant (`DESIGN/logs/s1-variant-f316-test.log`). It is rejected because it renumbers other output. Fragment rows' body bookmarks become `MailMerge1`, `MailMerge2` in place of `MailMerge2`, `MailMerge4` (R1), nested regions holding fragments become `MailMerge1` to `MailMerge4` in place of `MailMerge5`, `6`, `11`, `12` (R3), and region rows' fragment pictures take `wp:docPr` `1`, `2` in place of `2`, `4` (I2 region), because the post-expansion remap no longer reserves those ids a second time. Those outputs are correct today apart from the companions, so the variant changes bytes the defect does not require changing. Nested regions without fragments and image values in region rows were not probed.

Making the companions follow uses the function F-X316 added for exactly this case, `remap_rich_record_companions` (`:7457-7624`), at one more call site. Across every probe leg the body bookmark names are equal on the predecessor and the F-X319 prototype (`DESIGN/logs/base-run2.log`, `f319-proto-run1.log`).

### The product change

In the region branch of `expand_rich_body` (`:5458-5478`), as in `DESIGN/proto/f319-proto.diff`:

```rust
let end = find_body_region_end(items, index + 1, &name)?;
let records = resolve_region_records(scopes, data, &name)?;
let (shared_notes, shared_comments) =
    rich_shared_companions(document, &items[index + 1..end])?;
region_path.push(name.clone());
for (child_index, child) in records.iter().enumerate() {
    // ... expansion unchanged ...
    let remap =
        remap_rich_body_content(document, &mut child_content, identity_state)?;
    // The row's imported notes and comments follow its renamed bookmarks.
    remap_rich_record_companions(
        document,
        &child_content,
        &remap,
        &shared_notes,
        &shared_comments,
    )?;
    output.extend(child_content);
}
```

One private helper is added directly before `remap_rich_record_companions`:

```rust
/// The notes and comments that template content references. Every record and
/// region row that copies the content shares them.
#[allow(clippy::type_complexity)]
fn rich_shared_companions(
    document: &Document,
    content: &[Arc<BodyContent>],
) -> Result<(Vec<(StoryKind, i32)>, Vec<String>)> {
    let mut occurrence = document.clone_for_staging();
    occurrence.document.body.content = content.to_vec();
    occurrence.document.body.sect_pr = None;
    let xml = occurrence.document.to_xml()?;
    Ok((
        fragment_note_references(&xml)?,
        body_identity_values(&xml)?.comment_ids,
    ))
}
```

The `allow` is required: without it `cargo clippy -p rdocx --lib -- -D warnings` fails with `very complex type used` at the return type (`DESIGN/logs/f319-proto-clippy.log`). The file already uses the same attribute on `mail_merge_rich` (`:5147`). The helper has one caller in this story. It is not inlined, because F-X318, which depends on F-X319, replaces the section-mode computation at `:5231-5239` with a call to it and extends it with header and footer parts, so it becomes the single definition with two callers (`DESIGN/F-X318-design.md`, Rule 2).

The doc comment of `remap_rich_record_companions` (`:7457-7464`) becomes, reflowed:

```rust
/// Apply a later section record's or a region row's bookmark renames to the
/// notes and comments that record or row imported, so their REF fields and
/// anchors name its final bookmarks. The notes and comments are the closure
/// the importer copies: those its body references, the notes and comments a
/// selected note or comment references, and the replies linked to a selected
/// comment through commentsExtended. Notes and comments the template content
/// references are shared by every record and row and keep their references.
```

Its signature and body do not change. No type, trait, generic, module, file or public item is added.

### Why each part is needed

- The remap map. `remap_rich_body_content` already returns the map (`:7437`). The region branch now keeps it instead of dropping it.
- The shared exclusion is a no-behaviour-change policy, not a correctness rule. Notes and comments that the region's template slice references are template-held, so every row's copy references the same entry. Patching one with a row's map would point it at that row's bookmark: mutant N2 shows every reference then resolves, the held note to row 1's copy (`DESIGN/logs/f319-alone-mutant-A-N2-no-exclusion.log`). Under the answer to Q-F319-1 the held entry keeps its predecessor bytes instead, which for a held entry naming a bookmark inside the region means it stays dangling, as it does today (A5, Findings outside scope). The sets are computed once per region occurrence from `items[index + 1..end]`, the slice every row expands. A nested region's slice is a sub-slice, so the outer exclusion covers it.
- Nesting. An inner region patches its rows' companions with the inner map. The outer region's remap then renames the inner rows' bookmarks again, and the outer call finds the same companions through the outer row's content and patches them with the outer map. Section mode then applies its own remap and patch to records 2 and later. Each patch maps the names that the content currently holds, so the chain stays consistent (A4).

### Error order and atomicity

No refusal is added on any known input. `rich_shared_companions` serializes template content that `BodyIdentityState::from_documents` already serializes before expansion (`:14421-14422`). `remap_rich_record_companions` reads note and comment parts the importer has just written. Its refusals, `rich mail merge note part {part} is missing` (`:7502`) and the parse errors of the note and comment XML (`:7505`, `:7614`), need a part the importer did not write. A row without imports reaches only template-held entries, which are skipped before `ensure_fragment_note_part_staged` is called. Any error surfaces after the row's remap and before the next row's expansion, inside the same staging candidate, so the template and any prospective output stay uncommitted, as before.

### Cost

- `rich_shared_companions` runs once per region occurrence, including an occurrence with zero rows, where its result is unused. It costs one staging clone and one serialization of the region's template slice.
- `remap_rich_record_companions` runs for every row and returns at once when the row's remap renamed no bookmark (`:7472-7474`). A row whose region holds any bookmark, from a fragment or from the template, as A6 (b) of F-X316 does, now pays one more staging clone and one serialization of the row's content, plus a parse of the note and comment parts its references reach.

### Semver

`rdocx` (published 0.17.0) gains no public item and changes no signature. `mail_merge_rich` and `mail_merge_sections_rich` change output only where a region row imports a note or comment that references a bookmark the row renamed. Every such output previously held a dangling reference. By source reading, one benign case follows from the same rule: a fragment note that names a template region bookmark by a literal name the fragment does not define keeps that name through import, and is now renamed to its row's copy, where the predecessor left it dangling. Not probed. That is a patch-level fix.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| A region row's imported notes and comments follow the row's renamed bookmarks | `Document::mail_merge_rich` and `Document::mail_merge_sections_rich`, through `expand_rich_body` region rows at every nesting level | `remap_rich_record_companions` with the row's `BodyIdentityRemap` | Saved package, per-section ownership of note and comment REF fields and anchors |
| Template-held notes and comments keep their predecessor bytes | Same | `rich_shared_companions` over the region's template slice | Saved footnote and comment entry references |
| Body output unchanged | Same | Unchanged `remap_rich_body_content` | Body bookmark names, existing F-X316 digests |
| Section-mode companions unchanged | `mail_merge_sections_rich` records 2 and later | F-X316 call at `:5240-5249`, untouched | Existing F-X316 test |
| Excluded: table row regions | `expand_rich_rows`, `remap_rich_rows` | No fragment can be imported there (`:8788-8792`) | Inventory only |
| Excluded: flat merges, fragment import, template repeat | `mail_merge`, `mail_merge_sections`, `Document::import_fragment`, `render_template` | No region row path | Inventory only |
| Excluded: Python, WASM, CLI | No route | None | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `mail_merge_rich(&self, data: &MailMergeData, formatter: Option<&mut dyn FnMut(&MailMergeFormatContext<'_>, &mut MailMergeFormattedText) -> Result<()>>) -> Result<Vec<Document>>`, body region rows | Every REF and `w:anchor` in a note or comment a row's fragment imported names that row's own bookmark. Body names unchanged. Signature unchanged | `field.rs:5148-5190`, `:5452-5482` | A1, A3, A4 |
| `mail_merge_sections_rich`, same rows | Same per section, records 2 and later after the F-X316 section patch | `field.rs:5194-5259` | A2, A3, A4 |
| Template-held note or comment referenced from a region row | Its references are unchanged from the predecessor, even when they name a region bookmark that no longer exists | `rich_shared_companions` | A5 |
| One row, first row, zero rows | The first row is patched like any other. A zero-row region produces nothing and patches nothing | `:5461-5478` | A3, A7 |
| A fragment note naming a template region bookmark it does not define | Renamed to its row's copy. By source, not probed | `:7574-7589` | none |

## Dependency readiness

The backlog declares `**Depends on**: F-X316` (`docs/hld/14-development-backlog.md:9444`). F-X316's behaviour commit 2b1283d0 is an ancestor of 695c76c1, so `remap_rich_record_companions` exists at `:7457-7624`. F-X316 is integrated at 2b1283d0 and reviewed but not `done`: `docs/sprints/BACKLOG.md:898` and `docs/sprints/CURRENT_SPRINT.md:56` read `in-progress`. F-X319 cannot be claimed until F-X316 is `done` or an approved dependency-prefix checkpoint names it. Approval of this plan does not mark F-X316 done.

Under the answer to Q-F318-4, F-X319 is claimed and integrated before F-X318, and F-X318 depends on F-X319 (`docs/hld/14-development-backlog.md:9434`, at e430ac35). F-X318's plan (`DESIGN/F-X318-design.md`) builds on this plan's helper and call site. F-X319 does not wait for F-X318.

Re-pin at the claim Base: `field.rs:5452-5482`, `:5544-5562`, `:6662-6702`, `:6869-6876`, `:7433-7455`, `:7457-7624` and `:8788-8792` read as cited, and the region branch still discards the remap at the call cited as `:5476`.

## Acceptance criteria

A new test `rich_region_row_companions_follow_renamed_bookmarks` in `crates/rdocx/tests/integration_test.rs`, placed after `rich_section_merge_keeps_each_record_part_and_identity` (`:31098-32794`) and before `fn form_tag` (`:32796`). It follows the file's convention of local helpers. It defines locally `field`, `package_of`, `written`, `edit_part`, `insert_after`, `record`, `data`, `merged`, `sections`, `attr_values`, `references` and `tag_after`, a fixture `companion_fragment`, and `owned_companion_references`, the probe's `owned_companion_report`. Expected size is about 300 lines, of which about 90 are the ownership helper. F-X318's test defines its own copy of the shared helpers, as the F-X316 test does.

- The region template is `document_with_body_inner` (`:27673`) of `TableStart:Items`, the `Body` field paragraph and `TableEnd:Items`, each a field-only `MERGEFIELD` paragraph.
- The companion fragment for tag `T` is the F-X316 A6 (c) fragment (`:31944-31998`): footnote `note-T` and comment `comment-T`, each followed by `REF Target \h` and `<w:hyperlink w:anchor="Target">`, with a paragraph `<w:bookmarkStart w:id="0" w:name="Target"/>`, text `target-T`, `<w:bookmarkEnd w:id="0"/>` inserted first in the body.
- `tagged_rows(records, per)` gives each record `per` region rows whose `Body` is the companion fragment, tags `t1`, `t2` and on in order.
- `owned_companion_references` maps each bookmark in the saved main part to the tag of the `target-T` text inside its paragraph. Per section it walks the notes and comments the body reaches, and for each entry whose text carries `note-T` or `comment-T` reports each REF and anchor as `own` when the named bookmark's tag is `T`, `other-row U` when it is another row's, `dangling NAME` when no bookmark has that name. Entries without a tag are walked but not reported.
- Each leg is one string, also holding the saved main part's bookmark names. One `assert_eq!` compares the vector of `(leg, outcome)` pairs. Every leg asserts the template's saved bytes are unchanged, as `merged` does.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `tagged_rows(2, 2)` through `mail_merge_rich` | Two outputs. Output 1 `note-t1`, `note-t2`, `comment-t1`, `comment-t2`, each `ref own` and `anchor own`, output 2 the same for `t3`, `t4`. Body bookmarks `MailMerge2`, `MailMerge4` in each output | Native rich, body region | Predecessor RED: every reference `dangling MailMerge1` or `dangling MailMerge3`. GREEN fixed (`rev2-base-run2.log` and `f319-alone-run3.log`, `O1 region rich`, body names from `R1`) | none |
| A2 | `tagged_rows(2, 2)` through `mail_merge_sections_rich` | Section 1 `t1`, `t2`, section 2 `t3`, `t4`, every reference `own`. Body bookmarks `MailMerge2`, `MailMerge4`, `MailMerge9`, `MailMerge10` | Native sections, body region | Predecessor RED: section 1 `MailMerge1`, `MailMerge3`, section 2 `MailMerge5`, `MailMerge7`, all dangling. GREEN fixed (`O1 region sections`) | none |
| A3 | `tagged_rows(1, 1)` through both | `t1` references `own`, body `MailMerge2` | Native rich and sections | Predecessor RED, `dangling MailMerge1`. GREEN fixed (`O1 one row`) | none |
| A4 | Template `Groups` region around the `Items` region around `Body`. Two records, each with two groups of two rows, tags `n1` to `n8`, through both | Every reference `own`, 16 per output or section. Rich body `MailMerge5`, `6`, `11`, `12`. Sections those plus `MailMerge25` to `28` | Nested regions | Predecessor RED: `n1` to `n4` dangling `MailMerge1`, `3`, `7`, `9`. GREEN fixed (`O4 nested`, body names from `R3`) | none |
| A5 | A seed `Document::new()` with `add_footnote("held")` referenced from a paragraph and `add_comment` `heldcomment` on that paragraph. The footnote text and the comment text are each followed by `REF Item \h` and an anchor `Item`. The template is that seed's package with the body `TableStart:Items`, then `<w:p><w:bookmarkStart w:id="1" w:name="Item"/><w:commentRangeStart w:id="C"/>`, a run `item`, `<w:commentRangeEnd w:id="C"/>`, a run with `<w:commentReference w:id="C"/>`, `<w:bookmarkEnd w:id="1"/>`, a run with the held `<w:footnoteReference>`, `</w:p>`, then the `Body` field paragraph and `TableEnd:Items`, where `C` is the seed's comment id. (a) `tagged_rows(1, 2)` through `mail_merge_rich`. (b) `tagged_rows(2, 1)` through `mail_merge_sections_rich` | The held footnote's references stay `[("ref", "Item"), ("anchor", "Item")]` and the held comment's stay `[("ref", "Item"), ("anchor", "Item")]`, both dangling as on the predecessor. Every fragment note and comment reference `own` | Shared exclusion, notes and comments | Predecessor: held note and comment `Item` (GREEN), fragment references dangling `MailMerge1`, `MailMerge4` (RED). GREEN fixed (`O5 held rich`, `O5 held sections`) | none |
| A6 | Existing F-X316 test `rich_section_merge_keeps_each_record_part_and_identity`, which pins region bookmark names (A6 (b)) and prints the A6 (a) and A8 (c) digests, run with `--nocapture` | Passes, digests equal to the predecessor's | Body parity | Observed on the F-X319-alone prototype: passes, 19 digest lines equal (`DESIGN/logs/f319-alone-existing-integration.log` against `base-existing-integration.log`, the same test source). Also equal on the combined prototype | none |
| A7 | `tagged_rows(1, 0)`, a region with zero rows, through both | Returns, no note or comment reached, `[[]]` | Zero-row region, only the helper runs | GREEN on both, a control (`O0 zero rows`) | none |
| A8 | Existing controls, Test plan | Unchanged | All | Named in Test plan | Final gate |

Semantic predecessor RED: A1, A2, A3, A4 and the fragment references of A5. A5's held entries, A6, A7 and A8 are controls, GREEN on both. The test uses only public API present at 695c76c1, so it compiles on the predecessor. If a control differs on the predecessor, stop and revise this plan.

Backlog promises: the stale note and comment references are repaired, each to its own row's bookmark (A1 to A4), by one of the two named options with the choice justified (The choice), existing carriers with predecessor RED and fixed GREEN (Test plan), independent review and its own labelled commit (checklist), harness unchanged (Hash harness), no new public API, file or module (Approach, Semver).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Rich and sections, one and many rows, one and two records | Every imported reference names its own row's bookmark, body names equal to the predecessor | No companion call (N1), calling it only for rows after the first as section mode skips record 1 (N3), a rename once that reorders allocation, which changes body names |
| C2 | Nested regions under both modes | References resolve after two and three chained renames | A patch that maps import-time names rather than current names, or one applied only at the innermost level |
| C3 | Template-held note and comment on a region row | Held references unchanged | No exclusion (N2), no comment exclusion (N4) |
| C4 | Zero rows | Nothing produced, no refusal | A helper that assumes a row |
| C5 | Region merges without fragment companions | Byte-identical output | Any change to body allocation order |

Omitted axes: table row regions cannot import a fragment (`:8788-8792`). Comments reached through replies and notes reached through notes or comments use the closure that F-X316 A6 (c) already exercises through the same function, so they add no branch here. Named `MailMergeData.sources` regions resolve through `resolve_region_records` into the same branch. Headers and footers of region row fragments are F-X318's (its A6).

## Rejected alternatives

- Rename once by skipping imported items in the region remap. It breaks template bookmarks that span a fragment field (The choice).
- Rename once by tracking import-allocated identities in `BodyIdentityState`. New state for every identity kind.
- Rename once by importing without renaming. Equal fragment and template names merge into one map entry.
- Rename once by remapping the template slice before expansion. Prototyped and correct, but it renumbers fragment rows, nested regions and region pictures (The choice).
- Compute the shared set from the whole template, passed down through `expand_rich_body`. It adds a parameter to a ten-argument recursive function for a set the region's own slice already gives.
- Reuse the F-X316 section-mode `shared_notes` computation. It reads `self`, which `expand_rich_body` does not receive.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `rich_region_row_companions_follow_renamed_bookmarks` in `crates/rdocx/tests/integration_test.rs` between `:32794` and `:32796` | A1 to A5, A7 |
| local scoped | regression | Predecessor: export the claim Base with only the new test added, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test integration_test rich_region_row_companions -- --nocapture` | RED at the single equality, the legs named in Semantic predecessor RED |
| local scoped | regression | Fixed source, same command | GREEN |
| local scoped | regression | Mutants on the fixed source, applied in place in one target with the mutated sha256 recorded and a verified restore. N1 delete the new `remap_rich_record_companions` call. N2 pass `&[]` for both shared lists at the region call. N3 call it only when `child_index > 0`. N4 pass `&shared_notes, &[]`, dropping only the comment exclusion | N1 RED in at least A1 to A4 and A5's fragment references. N2 RED in at least A5, held note and comment `MailMerge2`. N3 RED in at least A1, A3, A4. N4 RED in at least A5, held comment `[("ref", "MailMerge2"), ("anchor", "MailMerge2")]` with the held note unchanged. Observed on the F-X319-alone prototype (`DESIGN/logs/f319-alone-mutant-A-N{1,2,3,4}-*.log`, `DESIGN/logs/rev2-f319-mutants-red-legs.txt`, mutated sha256 in `DESIGN/logs/mutant-file-shas.txt`, diffs `DESIGN/proto/mutant-f319-alone-mutant-A-N*.rs.diff`). Extra evidence on the combined prototype: N1 to N3 ran with the earlier probe, which has no O legs, and were RED in the R legs (`rev2-mutant-N{1,2,3}-*.log`). The comment-only mutant ran there as N4c and was RED only in the held comment (`rev2-mutant-N4c-*.log`). A mutant RED in more legs than listed is not a deviation |
| local scoped | regression | Existing controls on predecessor and fixed: `cargo test -p rdocx --test regression_test -- mail_merge rich_merge fragment header`, `cargo test -p rdocx --test integration_test -- template_merge_and_typed_insert rich_merge mail_merge rich_section_merge fragment --nocapture`, `cargo test -p rdocx --lib -- rich_mail_merge mail_merge fragment` | Unchanged pass counts. The F-X316 test's digest lines equal. Observed on the F-X319-alone prototype: 66, 12 with 1 ignored, and 16 passed on both trees, 19 digest lines equal (`DESIGN/logs/f319-alone-existing-*.log`) |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo check -p rdocx --all-targets`, `cargo clippy -p rdocx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass. `cargo clippy -p rdocx --lib -- -D warnings` and `rustfmt --check` of `field.rs` passed on the prototype |
| final sprint | risk rider | `/verify --full`, including step 10, Packaging, workspace tests with `--exclude rdocx-py --exclude rpptx-py`, the hash harness | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the rich merge paragraph, after "each repeated region or fragment occurrence receives fresh document identities before insertion." (`:2183-2184`): "REF fields and anchors in the notes and comments that a region row's fragment imported follow that row's renamed bookmarks."
- `docs/hld/10-bindings-spec.md`: none. Its rich merge paragraph states no identity rule.
- `docs/hld/14-development-backlog.md`: none by this story. Proposed for the INT at approval: the registered title "Keep region row fragment note and comment references in rich mail merge" names the rejected approach. A title that matches the chosen fix is "Keep region row fragment note and comment references in rich mail merge", which the commit subject below uses.

## Risk routing

- **Shared semantic behavior with multiple consumers** (`.claude/skills/differential-testing.md`, Composition and discriminating fixtures): one template and record set compared across `mail_merge_rich` and `mail_merge_sections_rich`, flat and nested regions, at save and reopen (A1 to A5).
- **Grammar, scope, compatibility mode or empty collection**: zero, one and many rows, one record and many, nested depth two, template-held and row-imported companions (C1 to C5).
- **Public API of a published crate**: no item added and no signature changed. Behaviour changes as Semver records. Final gate `/verify --full` step 10, Packaging, already in the sprint union.
- Not triggered: no parser or serializer, unit, layout, crate edge, trait, generic, module, file, flag or binding.

## Hash harness

Unchanged. `scripts/hash_harness.py` runs only `crates/rdocx/examples/generate_all_samples.rs` (`scripts/hash_harness.py:319-330`). That example calls no merge method (`grep -n "mail_merge\|import_fragment\|render_template" crates/rdocx/examples/generate_all_samples.rs` finds nothing), so no sample reaches the changed branch. Byte evidence for the changed route is A6, equal to the predecessor.

## Implementation checklist

- [x] Confirm F-X316 is `done` or covered by an approved dependency-prefix checkpoint, and complete every re-pin in Dependency readiness
- [x] Predecessor RED: the new test alone on an export of the claim Base, own target, failure diff recorded. Stop and revise if a control differs
- [x] Product: the region call, `rich_shared_companions` and the doc comment in `crates/rdocx/src/field.rs`, as Approach shows
- [x] GREEN on the fixed source, then N1 to N4 with mutated sha256 and verified restore
- [x] Existing controls, exits, counts and the F-X316 digest comparison from the runs
- [x] HLD 04 sentence
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X319, keep region row fragment note and comment references in rich mail merge`, with `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every promised operation has an entry point and an A-ID. The repair is invoked through the existing `mail_merge_rich` (A1, A3, A4, A5) and `mail_merge_sections_rich` (A2, A3, A4, A5), each reference proven to name its own row's bookmark. The note and comment halves of the shared exclusion are each discriminated (A5, N2, N4), body parity is A6, and the zero-row case is A7. No public operation is added. No binding exposes either method, so no binding disposition is needed. The one helper and the one call are defined once, in Approach. Every publisher of the stale state was searched by behaviour: the region remaps at `:5476` and `:8913` and the section remap at `:5241`. The table row remap cannot hold imported companions (`:8788-8792`), and the section remap is already followed by F-X316. No cached projection, XML placement change, numeric rule or performance budget is involved. Mutants N1 to N4 each name a rejecting A-ID and were observed on the F-X319-alone prototype that integrates first. The plan stays a draft until an independent contract pass finds it closed and the INT approves it. Approval does not mark F-X316 done.

## Findings outside scope

Logged under the answer to Q-F319-1. Not repaired by F-X319 and not promised by any A-ID.

- A template-held note or comment referenced from a region row, which names a bookmark inside the region, dangles on the predecessor and stays dangling with F-X319. Every row renames that bookmark, and one shared entry cannot follow every row (`DESIGN/logs/rev2-base-run2.log` and `f319-alone-run3.log`, `O5`, held `Item`). The same holds for table row regions, which rename through `remap_rich_rows` (`field.rs:7709-7730`). A5 pins that the shared entries keep their predecessor references.

## Open questions

Provisional IDs. The INT answered both on 2026-11-13 and recorded them at e430ac35.

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F319-1 | F-X319 A5, F-X316 | A template-held note or comment on a region row that names a region bookmark dangles on the predecessor and stays dangling. (A) Keep it out of scope and log it as a finding. (B) Register a new F-ID. (C) Point the shared entry at the first row's copy. Recommendation A | Answered, A. "a template-held note on a region row that names a bookmark inside the region are logged as findings outside both stories", e430ac35, `docs/sprints/CURRENT_SPRINT.md:325`. Logged under Findings outside scope |
| Q-F318-4 | F-X318, F-X319 | Both stories edit `remap_rich_record_companions` and the region call. (A) F-X319 first, F-X318 second, with F-X319 recorded as a dependency of F-X318. (B) Independent. Recommendation A | Answered, A. "F-X319 is claimed and integrated before F-X318, and F-X318 depends on F-X319", e430ac35, `docs/sprints/CURRENT_SPRINT.md:325`, and `docs/hld/14-development-backlog.md:9434` |

Checklist note, 2026-11-13, claude INT at batch integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f319-impl-1`. Predecessor RED and fixed GREEN held on every A-ID leg, mutants N1 to N4 ran in place against a saved fixed file with a verified restore, and the independent microscope pass 1 ended at 0 defects and 0 smells with its own probes P1 to P3 and mutants M5 to M8. The behaviour commit landed with the subject `F-X319, keep region row fragment note and comment references in rich mail merge`. Nitpick 1 reflowed the HLD 04 paragraph without changing a word. Nitpicks 2 and 3 are AS_BUILT notes, and the helper doc names section mode, which F-X318 adds.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the formal consumer F-X318, under the run-sprint dependency-prefix route. It actually passed predecessor RED and fixed GREEN on A1 to A5 with A7 green on both sources, mutants N1 to N4, the existing regression, integration and lib controls with the F-X316 digests equal, strict lint, format and prose, a hash harness with 49 entries matching, and independent microscope pass 1 at 0 defects and 0 smells. The provider source is integrated at `07975428`, the squash of the reviewed worker head `b431c8d3`. The region row companion remap and `rich_shared_companions` that F-X318 extends are in that source. Every final sprint obligation stays pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
