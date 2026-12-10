# F-X318, Give rich mail merge header and footer copies fresh identities and keep imported bookmark ids distinct

**Status**: completed
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X316, F-X319
**Test gate**: regression

Draft revision 4 of 2026-11-13, written under `/design F-X318 --draft`. The user chose under Q-S961-INT-32 to fix this defect in S96.1. Revision 1 is kept as `DESIGN/F-X318-design.rev1.md` (sha256 30ed65d3), revision 2 as `DESIGN/F-X318-design.rev2.md` (sha256 25f869ef), revision 2.1 as `DESIGN/F-X318-design.rev2.1.md` (sha256 ada7620c) and revision 3 as `DESIGN/F-X318-design.rev3.md` (sha256 f8e0e948).

Revision 4 answers design contract pass 2 (`DESIGN/F-X318-design-contract-pass-2.md`, sha256 504cdac9, 1 defect, 1 smell, 6 nitpicks) by finding ID:

| Finding | Where answered | How |
|---|---|---|
| D1 | Rule 1, A15, M14, M15 | Every copied part's identities are allocated and its defined names joined before any part is patched, and each part is then patched exactly once. K1 and K2 now resolve to `target-T` through both methods and `import_fragment`. M15 restores revision 3's patch-twice step and is RED only in A15. M14 is redescribed and stays RED only in A14 |
| S1 | HLD impact, header | Under the INT decision relayed with pass 2, the HLD 10 sentence is the implementer's edit. At approval the INT applies only the backlog sentence and the title, across six named carriers. The HLD 14 bullet reads "none by this story". The backlog sentence says `import_fragment` repeated an id rather than refused |
| N1 | Contract closure | `canonicalize_bookmark_ids` cited at `document.rs:27423-27514` |
| N2 | A14 | Exact section-mode names and the evaluation order are stated |
| N3 | Acceptance criteria | The opening sentence names every fixture and report |
| N4 | Consumer map | The T1 sentence is narrowed to T1, with Output parity governing template repeat in general |
| N5 | Pins, Dependency readiness | F-X319 is integrated at 07975428. The `field.rs` translation from the d1d597b7 lines to the integrated file is stated, with re-pin by content at the claim Base |
| N6 | Error order | The parse count is restated for the single-patch design |

The revision 3 finding table and the revision 2.1 note follow unchanged.

Revision 3 note:

Revision 3 answers design contract pass 1 (`DESIGN/F-X318-design-contract-pass-1.md`, sha256 180dec78, 2 defects, 7 smells, 8 nitpicks) by finding ID:

| Finding | Where answered | How |
|---|---|---|
| D1 | Rule 1, A14, M14, HLD impact | A second pass applies the joined map to every copied part, so a header's reference to a footer bookmark and the reverse follow in either order. Without it one direction dangles in each order (M14) |
| D2 | Pins, Dependency readiness, Acceptance criteria | Re-pinned at d1d597b7. F-X316 is `done`, F-X319 is approved at a524cfe3 and claimed at d1d597b7, cited as `.claude/plans/F-X319-design.md`. The moved `document.rs` and test anchors are listed, and the test placement joins the re-pin list |
| S1 | Output parity, C8 | The parity boundary now covers note and comment bookmarks and the one canonicalization effect |
| S2 | A7, HLD impact | A7 pins that the imported section's reused header names the destination's bookmark |
| S3 | Consumer map | Template repeat with a note-defined bookmark observed unchanged (T1). Building blocks and the Python forwarders mapped for the companion loop |
| S4 | Acceptance criteria | The A13 and A14 fixtures and reports are defined in the preamble |
| S5 | Semver, Error order | The newly reachable range-ownership refusal is declared, as inventory consistent with the body and notes |
| S6 | HLD impact | Backlog text and title proposed for the INT to apply at approval. Revision 4 corrects the owner of the HLD 10 sentence |
| S7 | Test plan | F-X319's test joins the integration control filter, with the probe-level evidence cited |
| N1 to N8 | Where each points | The `document.rs` sha source, the M13 wording, "every record and row", matrix order, anchors, a shared-id leg (A13 (g)), expected control counts per side, and the C1 and C2 regression account |

The revision 2.1 note follows unchanged.

Revision 2.1 folds in Q-F318-6 under the INT answer of 2026-11-13, relayed by the coordinator in its message asking for revision 2.1. The INT records it on canonical when it approves this plan. Bookmark ids defined in imported note and comment copies are preserved like header ids (Rule 1, "Preserved bookmark ids"), reproduced as C1 and C2, proven by A13 and rejected by mutant M13. The I3 finding leaves Findings outside scope. No other pin, rule, A-ID or mutant changed.

The rest of this header is revision 2's.

Revision 2 applies the INT answers to revision 1's open questions and widens the story as the INT directed:

| Item | Answer and source | Where applied |
|---|---|---|
| Q-F318-1 | Repair the shared importer for every consumer, with no Python leg. Recorded at e430ac35, `docs/sprints/CURRENT_SPRINT.md:325` | Consumer map, Open questions |
| Q-F318-2 | P12 and P13 are folded into F-X318, now size L. Copied header and footer content receives fresh identities: bookmark ids and names, drawing ids, and every other identity the body remap covers. Recorded at 38ba5ee8, `docs/sprints/CURRENT_SPRINT.md:323`, and `docs/hld/14-development-backlog.md:9430-9438` | Problem, Rules 1 and 3, A10 to A12, M7 to M12 |
| Q-F318-4 | F-X319 first, and F-X318 depends on F-X319. Recorded at e430ac35, `docs/sprints/CURRENT_SPRINT.md:325`, and `docs/hld/14-development-backlog.md:9434`, `**Depends on**: F-X316, F-X319` | Header, Dependency readiness |
| Q-F318-5 | Template range behaviours are logged as findings outside scope. Recorded at e430ac35, `docs/sprints/CURRENT_SPRINT.md:325` | Findings outside scope |

Pins: every `field.rs` line cited below is the d1d597b7 line of `crates/rdocx/src/field.rs` sha256 b38a6324, as the F-X316 behaviour commit 2b1283d0 left it. F-X319 has since been integrated at 07975428, with its local provider checkpoint at f32b593f, and `field.rs` at f32b593f is sha256 39efd021. That file adds 11 lines in the region branch of `expand_rich_body` and 16 more before `remap_rich_record_companions`. So a cited line up to `:5458` is unchanged, a cited line from the end of the region branch to `:7455` moves by 11, for example the copy loop `:6487` to `:6498` and the identity map `:6662` to `:6673`, and a cited line from `:7457` on moves by 27, for example `remap_rich_record_companions` `:7465` to `:7492`, `fragment_marker_id_edits` `:8012` to `:8039` and `remap_fragment_xml_identities` `:14532` to `:14559`. The implementer re-pins every `field.rs` anchor by content after rebasing onto the integrated F-X319, and the F-X319 doc comment found there is the one Rule 2 replaces. F-X308 (e7cc614b) changed `crates/rdocx/src/document.rs` (now sha256 0bba2cd6) and `crates/rdocx/tests/integration_test.rs`, and every `document.rs` line below is the d1d597b7 line, unchanged at f32b593f, where `document.rs` is still sha256 0bba2cd6. Test placement lines are the f32b593f lines, after F-X319's test landed. Evidence runs before revision 3 used exports of f5724b85, 38ba5ee8 and 695c76c1, whose `field.rs` is the same b38a6324 file.

Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f318-f319-design-1` (called `DESIGN` below). The probe is `DESIGN/probes/f318_f319_probe.rs`, run as an extra integration binary in each export only. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` throughout.

- Revision 1 evidence: one `git archive f5724b85` export with its own target. Predecessor runs `DESIGN/logs/base-run1.log` to `base-run4.log`, prototype runs `f318-proto-run1.log` to `run3.log`.
- Revision 2, F-X316 predecessor: one `git archive 115da755` export (the parent of 2b1283d0, `field.rs` sha256 db2dcd34) with its own target, run `DESIGN/logs/pred316-run1.log`.
- Revision 2, HEAD: one `git archive 38ba5ee8` export with its own target, whose sources equal 695c76c1. Predecessor runs `DESIGN/logs/rev2-base-run1.log` and `rev2-base-run2.log`, prototype runs `rev2-proto-run1.log` to `run4.log`, mutants `rev2-mutant-*.log`, controls `rev2-fixed-existing-*.log`. Each run's source sha256 is in its `.sha.txt` file where one exists.
- The revision 2 prototype builds on the F-X319 prototype (`DESIGN/proto/field.f319.rs`, sha256 15ec493f). `DESIGN/proto/f318r2-on-f319.diff` changes `field.rs` (141 changed lines, result `DESIGN/proto/field.f318r2.rs`, sha256 7aa24e69). `DESIGN/proto/f318r2-document.diff` changes `document.rs` (5 changed lines, result `document.rs` sha256 de58210a, recorded in `DESIGN/logs/rev2-fixed-existing-field-sha.txt`). `DESIGN/proto/f318r2-f319-combined.diff` is the combined `field.rs` change against the predecessor.
- Revision 2.1, HEAD: one `git archive 695c76c1` export with its own target. Predecessor run `DESIGN/logs/rev21-base-run1.log`, prototype run `rev21-proto-run1.log`, mutant `rev21-mutant-M13-no-companion-preserve.log`, controls `rev21-fixed-existing-*.log`, clippy `rev21-proto-clippy.log`. The revision 2.1 prototype is `DESIGN/proto/f318r21-on-f318r2.diff` (19 changed lines on revision 2, result `field.rs` sha256 3dbb412c, `DESIGN/proto/field.f318r21.rs`) and `DESIGN/proto/f318r21-document.diff` (the method and its doc comment, result `document.rs` sha256 46842322). `DESIGN/proto/f318r21-on-f319.diff` is the whole F-X318 `field.rs` change on F-X319 (160 changed lines).
- Revision 3, HEAD: one `git archive d1d597b7` export with its own target. Predecessor run `DESIGN/logs/rev3-base-run1.log`, prototype run `rev3-proto-run1.log` (`field.rs` 77184ab4, `document.rs` 52a34bd2), mutant `rev3-mutant-M14-no-second-pass.log`, controls `rev3-fixed-existing-*.log`, clippy `rev3-proto-clippy.log`, rustfmt `rev3-proto-fmt.log`. The revision 3 prototype is `DESIGN/proto/f318r3-on-f318r21.diff` (9 changed lines, result `DESIGN/proto/field.f318r3.rs`) and `DESIGN/proto/f318r3-document.diff` (5 changed lines against the d1d597b7 `document.rs`). `DESIGN/proto/f318r3-on-f319.diff` is the whole F-X318 `field.rs` change on F-X319 (169 changed lines). The earlier probe legs give the same lines on the d1d597b7 export as on 695c76c1, predecessor and prototype alike.
- Revision 4: one `git archive d6fe39bc` export with its own target, with F-X319's `field.rs` sha256 39efd021 layered in. That file is byte-identical to the integrated F-X319 `field.rs` at 07975428 and f32b593f, and it differs from the custody F-X319 draft only in the doc comment that Rule 2 replaces, so revision 3 applied to it equals `DESIGN/proto/field.f318r3.rs`. Predecessor run `DESIGN/logs/rev4-base-run1.log` (`field.rs` b38a6324), revision 3 run `rev4-r3-run1.log`, prototype run `rev4-proto-run1.log` (`field.rs` 0c53a341, `document.rs` 52a34bd2), mutants `rev4-mutant-R4-*.log` with `DESIGN/logs/rev4-mutants-red-legs.txt`, controls `rev4-fixed-existing-*.log` and, with the canonical f32b593f `integration_test.rs` (sha256 3df65e51) that holds F-X319's test, `rev4-fixed-existing-integration-f319test.log`, clippy `rev4-proto-clippy.log`, rustfmt `rev4-proto-fmt.log`. The revision 4 prototype is `DESIGN/proto/f318r4-on-f318r3.diff` (75 changed lines), `DESIGN/proto/f318r4-on-f319.diff` (the whole F-X318 `field.rs` change on the integrated F-X319, 163 changed lines) and `DESIGN/proto/f318r4-document.diff` (5 changed lines). Every non-K probe leg gives the same line on revision 4 as on revision 3.
- The prototypes are evidence only and are not a product change. Every export and target was removed with `rm -r` after its runs (`DESIGN/logs/cleanup.txt`).

## Problem

### References in copied headers and footers

A fragment paragraph that carries section properties brings its `w:headerReference` and `w:footerReference` targets along. The importer collects every main-part relationship the fragment's dependency XML uses (`crates/rdocx/src/field.rs:5962-6012`), discovers their closure (`:6404-6410`), reserves fresh part names (`:6430-6445`) and copies the parts byte for byte (`:6487-6516`, `copy_fragment_part`, `:8433-8509`). It then builds its identity map from the fragment body, the note copies and the selected comments only (`identity_xml`, `:6662-6684`) and applies that map to the body (`:6788-6796`), the comments (`:6685-6702`) and the notes (`:6869-6876`). The copied header and footer parts never receive it. A REF field or `w:anchor` in a copied header or footer keeps the fragment's original bookmark name, which the import renamed.

In section mode a second rename follows. F-X316 remaps every record after the first (`:5240-5249`) and makes that record's imported notes and comments follow (`remap_rich_record_companions`, `:7457-7624`). Its closure starts from note and comment references only (`:7483-7489`), so a later record's header and footer copies keep the import-time name, or keep a template bookmark name that the section remap renamed for that record.

Found by the F-X316 microscope pass 4 (`~/rdocx-temp-custody-20261112/s961-f316-impl-1/reviews/F-X316-microscope-pass-4.md`, S1, probes P7 and P8). Reproduced on the predecessor (`DESIGN/logs/base-run4.log`, equal at HEAD in `rev2-base-run1.log`) with header and footer both covered. The header holds `REF {name} \h` as `w:fldSimple` and an anchor, and the footer holds the same REF as a complex field (`w:fldChar` and `w:instrText`) and an anchor. Each section of the saved main part is checked against the header and footer parts its own `w:headerReference` and `w:footerReference` name. A reference is `own` when that section holds the bookmark, `other` when another section does, `dangling` otherwise. `evaluate_fields` gives the REF outcome a field update would apply.

| Case | Predecessor references | Predecessor REF evaluation |
|---|---|---|
| P7. Three records, each fragment's header and footer name its own body bookmark `Target`, `mail_merge_rich` | every output `Target dangling` in header and footer | `KeepStored { diagnostic: "REF target Target was not found, stored display retained" }` |
| P7 through `mail_merge_sections_rich` | every section `Target dangling`, parts `header1`, `header1-merge-1`, `header1-merge-2` and the same for footers | same, six times |
| P8. The template holds `Mark` around `MERGEFIELD Name`, each fragment header and footer name `Mark`, sections | record 1 `Mark own`, records 2 and 3 `Mark other` | `Resolved("name-red")` six times, record 1's name in every section |
| P10. `Document::import_fragment` of the P7 fragment twice, red then green, default policy and `rename_all` | `Target dangling` in both copies | `KeepStored`, not found |
| P10b. The same red fragment twice, default policy | the second import reuses `header1.xml` and `footer1.xml`, both `Target dangling` | `KeepStored`, not found |
| P11. Body region rows whose fragment carries the header and footer, both modes | `Target dangling` | `KeepStored`, not found |

### Identities defined inside copied headers and footers

The importer copies header and footer bytes verbatim, so every identity defined inside them is repeated in each copy. Two probes, each a fragment with a mid-body section break:

- I1 (P12 widened). The header defines `<w:bookmarkStart w:id="7" w:name="HdrMark"/>` and references it, and the body references `HdrMark` too.
- I2 (P13 widened). The header holds a picture (`wp:docPr` and `pic:cNvPr`), a block content control with `w:id` 5, a paragraph with `w14:paraId`, and an insertion `w:ins` with `w:id` 9. The body holds a picture too.

| Case | F-X316 predecessor 115da755 (`pred316-run1.log`) | HEAD (`rev2-base-run1.log`) |
|---|---|---|
| I1, `mail_merge_rich` | returns, each output's body REF resolves to its header, `hm-red`, `hm-green`, `hm-blue` | same |
| I1, `mail_merge_sections_rich`, three records | returns a wrong document: every section references record 1's single `header1.xml`, every REF evaluates `hm-red` | refuses, `Other("duplicate bookmark id 7 in authored XML")` |
| I1, `import_fragment` twice, default and `rename_all` | refuses, `duplicate bookmark id 7` | same |
| I1, region rows, two rows, both modes | refuses, `duplicate bookmark id 7` | same |
| I2, `mail_merge_sections_rich` | returns a wrong document, one aliased `header1.xml` | returns three header copies, each with `wp:docPr` 2, content control 5, `w:ins` 9 and one `w14:paraId` |
| I2, `import_fragment` twice and region rows | returns, two copies with equal `wp:docPr`, content control and `w:ins` ids | same |
| I4, I2 with the header's picture paragraph repeated, both methods | not run | refuses, `Other("duplicate drawing id 2 in authored XML of part /word/header1.xml")`, and in sections for `/word/header1-merge-1.xml` (`rev2-base-run2.log`) |

So the section-mode refusal of P12 is new with F-X316. Its predecessor returned a wrong document, with every later section aliasing record 1's header, so no record but the first had its own header. F-X316 made later records keep their own header copies, which exposed the repeated id to the reopen check `reject_new_repeated_bookmark_ids` (`crates/rdocx/src/document.rs:6310-6324`). The input moved from a wrong result to a refusal, and the refusal for `import_fragment` and region rows predates F-X316. Repeated drawing, content control, annotation and paragraph ids are not refused, so they reach the saved package. Word expects `wp:docPr` ids and content control ids to be unique in a document.

### Bookmarks defined in imported notes and comments

The same renumbering reaches bookmarks that a fragment's footnote or comment defines. The importer maps them with the body through `identity_xml` (`field.rs:6662-6684`), so their new ids are authored rather than preserved, and `canonicalize_bookmark_ids` later renumbers a body bookmark onto one of them. Reproduced at HEAD (`DESIGN/logs/rev21-base-run1.log`). C1's footnote defines `<w:bookmarkStart w:id="5" w:name="NoteMark"/>` with text `nm-T`, and C2's comment defines `<w:bookmarkStart w:id="6" w:name="CommentMark"/>` with text `cm-T`. In each, the body holds `Target` and a REF and anchor to the companion bookmark.

| Case | HEAD |
|---|---|
| C1 and C2, `mail_merge_rich`, three records | returns, each output's REF resolves, `nm-a` or `cm-a` and so on |
| C1 and C2, `mail_merge_sections_rich`, three records | refuses, `Other("duplicate bookmark id 1 in authored XML")` |
| C1 and C2, region rows, two rows, both methods | refuses, same message |
| Regression account | C1 and C2 were not run on the F-X316 predecessor 115da755. By source, its section mode kept only record 1's package, so later records' note and comment copies were dropped and could not collide. Its region rows and `import_fragment` used the same importer map. Not observed, so the plan makes no regression claim for C1 and C2 |
| C1 and C2, `import_fragment` twice, `rename_all` | returns with body ids `0`, `1` and companion ids `1`, `3`, so id 1 repeats, and both REFs evaluate `KeepStored`, `REF target ... was not found` |

### Who reads those headers

- Field evaluation and update. `field_story_parts` (`field.rs:1004-1036`) adds every header and footer part a section references, through `referenced_header_footer_parts` (`:18704-18760`). `evaluate_fields` (`:3161-3179`) and `update_fields` (`:3395-3403`) evaluate their REF fields against the document bookmarks (`evaluate_ref`, `:17901-17996`). A dangling REF keeps its stored text with the diagnostic above, and in P8 every later section's header would be updated to record 1's name.
- Rendering draws the stored field result, so a header changes on a page only after a field update. A `w:anchor` in a header is not turned into an internal PDF link: the layout engine reads `hyperlink.anchor` only to detect `_Toc` entries (`crates/rdocx-layout/src/engine.rs:12777`).
- The reopen identifier scan (`document.rs:6080-6097`) and its repeated-id refusal (`:6310-6324`) read every part, headers included.
- Word follows REF fields and anchors by bookmark name when it updates fields or the reader clicks the link. A dangling name gives "Error! Reference source not found." on update. This is stated from Word's documented REF semantics, not from an oracle run.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, "Stored-package validation and damaged-input refusal", the rich merge paragraph at lines 2174 to 2198, in particular "It allocates every destination part name first, copies bytes and content types, preserves part-local relationship ids, and rewrites main-body relationship ids to the new document scope." (`:2179-2182`), "each repeated region or fragment occurrence receives fresh document identities before insertion" (`:2183-2184`) and "REF fields and anchors in the notes and comments they imported follow those renamed bookmarks" (`:2191-2193`).
- `docs/hld/04-opc-and-packaging.md`, the mail merge paragraph at lines 2152 to 2161 on section-mode header and footer discovery.
- `docs/hld/10-bindings-spec.md`, "Native Word facade stability", `Document::import_fragment` at lines 1815 to 1823, "The import closes note, comment, binding-store and reachable OPC companions and remaps conflicting identities in one package-authoritative transaction."
- `docs/hld/10-bindings-spec.md`, the rich merge paragraph at lines 2849 to 2872.
- `docs/hld/14-development-backlog.md`, F-X318, lines 9430 to 9438.

## Approach

`crates/rdocx/src/field.rs` changes, and `crates/rdocx/src/document.rs` gains one `pub(crate)` method. Three rules.

### Rule 1, the importer gives each header and footer part it copies fresh identities and renames its references

In `import_fragment_content_with_state`, the copy loop (`:6487-6516`) records each header or footer part it copies under a fresh name:

```rust
let mut copied = HashSet::new();
let mut copied_stories = Vec::new();
for (selected_owner, destination_owner, relationship_id, relationship, source_part) in imports {
    // A header or footer copied under a fresh name, not an equivalent part
    // the destination already held, receives fresh identities below.
    let fresh_story = [rel_types::HEADER, rel_types::FOOTER]
        .contains(&relationship.rel_type.as_str())
        && part_map
            .get(&source_part)
            .is_some_and(|part| document.package.get_part(part).is_none());
    let destination_part = copy_fragment_part(/* unchanged */)?;
    if fresh_story {
        copied_stories.push(destination_part.clone());
    }
    // ... relationship allocation unchanged ...
}
```

The loop that builds `identity_xml` (`:6662-6678`) records the bookmark ids that the note and comment copies define, and the ids their renamed copies receive are preserved once the map exists:

```rust
let mut identity_xml = fragment_xml.clone();
// Bookmark ids defined in note and comment copies, which main-body
// bookmark canonicalization must treat as occupied once renamed.
let mut companion_bookmark_ids = Vec::new();
for note in &note_copies {
    let values = body_identity_values(&wrap_fragment_companion(&note.xml))?;
    validate_fragment_identity_ownership(&values)?;
    companion_bookmark_ids.extend(values.bookmark_ids);
    identity_xml.extend_from_slice(&note.xml);
}
if let Some(comments) = /* unchanged */ {
    companion_bookmark_ids
        .extend(body_identity_values(&wrap_fragment_companion(&comments))?.bookmark_ids);
    identity_xml.extend(comments);
}
let (_, mut identity_remap) = remap_fragment_xml_identities(/* unchanged */)?;
for old in &companion_bookmark_ids {
    if let Some(new) = identity_remap.bookmark_ids.get(old) {
        let new = new
            .parse::<i32>()
            .map_err(|_| Error::Other(format!("invalid reserved bookmark id {new}")))?;
        Arc::make_mut(&mut document.identifiers).preserve_bookmark_id(new);
    }
}
```

The note values were already computed for `validate_fragment_identity_ownership`, so the note half reuses them. The comment XML is the one `identity_xml` already appends.

Directly after that, before the comments, notes and body take the map, every copied part is allocated first and patched once afterwards:

```rust
// Each copied header or footer receives fresh identities of its own. Every
// part is allocated, and the names it defines joined to the map, before
// any part is patched, so each part is patched exactly once and references
// between copied parts follow in either order. The body, notes and
// comments take the joined map below.
let mut stories = Vec::with_capacity(copied_stories.len());
for part in &copied_stories {
    let (xml, wrapped, remap) = allocate_copied_story(document, identity_state, part)?;
    for (old, new) in &remap.bookmark_names {
        identity_remap
            .bookmark_names
            .entry(old.clone())
            .or_insert_with(|| new.clone());
    }
    stories.push((part, xml, wrapped, remap));
}
for (part, xml, wrapped, mut remap) in stories {
    for (old, new) in &identity_remap.bookmark_names {
        remap
            .bookmark_names
            .entry(old.clone())
            .or_insert_with(|| new.clone());
    }
    let patched = unwrap_fragment_companion(&patch_body_identity_attributes(&wrapped, &remap)?);
    let patched = freshen_fragment_marker_ids(document, &patched)?;
    if patched != xml {
        document.package.set_part(part, patched);
    }
}
```

The new private function, placed after `patch_story_bookmark_names` (Rule 2):

```rust
/// Allocate fresh identities for one copied header or footer part, as the
/// fragment body receives them: bookmark ids and names, content control ids,
/// drawing ids and non-visual drawing ids, with paragraph ids dropped. The
/// reserved bookmark ids are preserved for main-body canonicalization.
/// Returns the part's bytes, its uniquified wrapped form and its own map.
#[allow(clippy::type_complexity)]
fn allocate_copied_story(
    document: &mut Document,
    identity_state: &mut BodyIdentityState,
    part: &str,
) -> Result<(Vec<u8>, Vec<u8>, BodyIdentityRemap)> {
    let xml = document
        .package
        .get_part(part)
        .ok_or_else(|| Error::Other(format!("rich mail merge story part {part} is missing")))?
        .to_vec();
    let wrapped = uniquify_drawing_ids_in_xml(&wrap_fragment_companion(&xml))?;
    let (_, remap) = remap_fragment_xml_identities(
        &wrapped,
        Arc::make_mut(&mut document.identifiers),
        identity_state,
        true,
    )?;
    // Main-body bookmark canonicalization must treat these ids as occupied.
    for id in remap.bookmark_ids.values() {
        let id = id
            .parse::<i32>()
            .map_err(|_| Error::Other(format!("invalid reserved bookmark id {id}")))?;
        Arc::make_mut(&mut document.identifiers).preserve_bookmark_id(id);
    }
    Ok((xml, wrapped, remap))
}
```

`remap_fragment_xml_identities` patches a copy of `wrapped` that is discarded. Only the map it returns is used, so the patch below is the one application. The `allow` matches `rich_shared_companions`, whose tuple return needs it too.

The new method on `DocumentIdentifiers` in `document.rs`, placed after `reserve_bookmark_id` (`:6340-6344`):

```rust
/// Keep a bookmark id reserved for a header, footer, note or comment part
/// occupied when main-body bookmark ids are canonicalized.
pub(crate) fn preserve_bookmark_id(&mut self, id: i32) {
    self.preserved_bookmark_ids.insert(id);
}
```

Each step has a reason and an observation:

- **One map per part.** `remap_fragment_xml_identities` (`field.rs:14532-14578`) is the function that gives the fragment body its fresh identities. It reserves bookmark and `wp:docPr` ids from `DocumentIdentifiers`, content control and non-visual drawing ids and names from the shared `BodyIdentityState`, and with `true` drops `w14:paraId` and `w14:textId` as the body and notes have them dropped (`:6771`). It is called once per copied part on that part alone. A body picture and a header picture with the same `wp:docPr` value are different drawings. One map over both would give them one new id, so the header is not added to `identity_xml`.
- **Uniquify first.** The remap is keyed by value and uniquifies repeated `wp:docPr` ids internally. The function patches its own uniquified `wrapped`, so two drawings in one header that share an id receive two ids (A12, M12).
- **Annotation ids.** `freshen_fragment_marker_ids` (`:8003-8010`) gives revision, move, permission and custom XML range ids values no package part holds, as the importer does for the body (`:6908`) and notes (`:6877`) (A11, M10).
- **Preserved bookmark ids.** `canonicalize_bookmark_ids` (`document.rs:27423-27514`) renumbers the main body's authored bookmarks from the lowest id that `preserved_bookmark_ids` leaves free (`:27439`). A header id reserved during the import is not preserved, so a later body bookmark was renumbered onto it. The first prototype without this step refused `I1 sections` with `duplicate bookmark id 1 in authored XML` and gave an `import_fragment` body bookmark and a header bookmark the same id 1 (`DESIGN/logs/rev2-proto-run1.log`). Preserving the reserved header ids fixes both (M8). Bookmark ids defined in note and comment copies come from the same map and fail the same way (C1, C2), so the ids their copies receive are preserved too (A13, M13). A body bookmark that shares a value with a companion bookmark receives the same new id from the value-keyed map. Preserving that id then makes canonicalization move the body bookmark to a free id, which separates them. Drawing ids need no such step, because drawing canonicalization already counts the live ids of related story parts as occupied (`document.rs:28593-28598`).
- **Names defined in the header.** The header's own renames are joined to the importer's map in the allocation loop, before the comments (`field.rs:6685-6702`), notes (`:6869-6876`) and body (`:6788-6796`) are patched, so a body REF to a header bookmark follows it. Without the join that REF dangles in every mode, a new defect for `mail_merge_rich`, which resolved it before (`rev2-proto-run1.log`, M9). On a name defined both in the header and elsewhere in the fragment, the earlier definition keeps the key, which is the `or_insert` rule the importer already uses for repeated values.
- **References between copied parts.** `imports` follows the document order of the relationship references (`field.rs:5968`, `:5979-6012`), so a header can come before or after the footer whose bookmark it references. Every part's map is allocated and its defined names joined before any part is patched, so each part's patch already holds every copied part's renames and a reference to a bookmark that any copied part defines follows it in either order (A14, M14).
- **Exactly one application.** `BodyIdentityState::from_documents` reserves only the destination's names (`field.rs:14412-14457`), and `allocate_name` skips only those (`:14476-14486`), so a fresh `MailMerge` name can equal an original name the fragment holds. Each part is therefore patched exactly once, with its own map joined under the full importer map, as the body is patched once with the importer's map. Revision 3 patched each part a second time with the joined map. A reference renamed to `MailMerge1` in the first application was renamed again when `MailMerge1` was also an original name in the fragment, and resolved to the wrong bookmark (A15, `rev4-r3-run1.log`, `decoy-a` and `hdecoy-a`, M15).
- **References to the fragment's other bookmarks.** The importer's `bookmark_names` are joined under the part's own renames, so a header REF to a body, note or comment bookmark names its renamed copy. `collect_body_reference_edits` (`:15354-15431`) rewrites `w:fldSimple/@w:instr`, complex `w:instrText` and `w:hyperlink/@w:anchor`.
- **The fresh-copy guard.** Under a reuse policy, `equivalent_fragment_leaf_part` (`:6924-6954`) can map the fragment's header onto a byte-equal leaf part the destination already holds (`:6430-6440`). That part belongs to the destination and is left unchanged. A freshly reserved name never exists in the package before `copy_fragment_part` writes it, so "absent before the copy" is exactly "not reused" (A7, M3).
- **Whole parts.** A header or footer is wrapped in the `FRAGMENT_COMPANION_OPEN` wrapper F-X316 uses for whole note parts (`:7572-7589`), so the scanners, which read only inside a `w:body`, see the `w:hdr` or `w:ftr` root.

Comment ids are not mapped, because comment ranges are not allowed in headers and footers and `remap_fragment_xml_identities` does not map them. Bookmark ownership inside a header is not validated as `validate_fragment_identity_ownership` validates notes (`:6664-6666`). An unpaired header bookmark keeps its value mapping, as the body remap's own value mapping does.

### Rule 2, a later record's or region row's header and footer copies follow its rename

F-X319 adds `rich_shared_companions` and calls `remap_rich_record_companions` from the region branch (`.claude/plans/F-X319-design.md`). This plan extends both:

```rust
/// The notes, comments and header and footer parts that template content
/// references. Every record and region row that copies the content shares
/// them.
#[allow(clippy::type_complexity)]
fn rich_shared_companions(
    document: &Document,
    content: &[Arc<BodyContent>],
) -> Result<(Vec<(StoryKind, i32)>, Vec<String>, Vec<String>)> {
    // ... F-X319 body ...
    Ok((
        fragment_note_references(&xml)?,
        body_identity_values(&xml)?.comment_ids,
        header_footer_part_names(&occurrence),
    ))
}

/// Every header and footer part that a document's sections reference.
fn header_footer_part_names(document: &Document) -> Vec<String> {
    [true, false]
        .into_iter()
        .flat_map(|is_header| referenced_header_footer_parts(document, is_header, true))
        .map(|(part, _)| part)
        .collect()
}

/// Rename, by `names`, the bookmarks one whole header or footer part
/// references or defines.
fn patch_story_bookmark_names(
    document: &mut Document,
    part: &str,
    names: &BodyIdentityRemap,
) -> Result<()> {
    if names.bookmark_names.is_empty() {
        return Ok(());
    }
    let xml = document
        .package
        .get_part(part)
        .ok_or_else(|| Error::Other(format!("rich mail merge story part {part} is missing")))?;
    let patched = unwrap_fragment_companion(&patch_body_identity_attributes(
        &wrap_fragment_companion(xml),
        names,
    )?);
    if patched != xml {
        document.package.set_part(part, patched);
    }
    Ok(())
}
```

`remap_rich_record_companions` gains `shared_stories: &[String]` after `shared_comments`, and patches the record's own header and footer parts right after it builds `occurrence` (`:7479-7481`):

```rust
// Header and footer parts the record's own section breaks reference.
for part in header_footer_part_names(&occurrence) {
    if !shared_stories.contains(&part) {
        patch_story_bookmark_names(document, &part, &names)?;
    }
}
```

`names` there is the record remap's `bookmark_names` only. Rule 2 needs no fresh identities: each record's or row's copies already received distinct ones from Rule 1, because every import draws from the one shared candidate and `BodyIdentityState`. A header-defined name is fresh and never a key of the record map, which holds the names the record's body defines, so Rule 2 renames only references to body bookmarks.

`occurrence` holds exactly the record's or row's content over the candidate's package, so `referenced_header_footer_parts(.., true)` resolves the section breaks of that content, including those inside block content controls, the discovery `field_story_parts` uses for field evaluation. The template's own headers and footers are excluded through `shared_stories`, as template notes and comments already are.

`mail_merge_sections_rich` replaces its inline shared computation (`:5231-5239`) with the helper, so section mode and region rows use one definition, and F-X318 gives `rich_shared_companions` its second caller:

```rust
let (shared_notes, shared_comments, shared_stories) = if records.len() > 1 {
    rich_shared_companions(&candidate, &template)?
} else {
    Default::default()
};
```

It then passes `&shared_stories` to `remap_rich_record_companions` (`:5242-5248`), and the F-X319 region call passes its third value. The helper reads the template content that `candidate` was cloned from (`:5208-5211`), so its note and comment sets equal the predecessor's `self.document.to_xml()` sets. The final `w:sectPr` is not record content, so dropping it changes no set a record can reach. The doc comment of `remap_rich_record_companions` becomes: "Apply a later section record's or a region row's bookmark renames to the header and footer parts, notes and comments that record or row imported, so their REF fields and anchors name its final bookmarks. The headers and footers are those its own section breaks reference. The notes and comments are the closure the importer copies: those its body references, the notes and comments a selected note or comment references, and the replies linked to a selected comment through commentsExtended. Headers, footers, notes and comments the template content references are shared by every record and row and keep their references."

### Rule 3, the identity placement

| Identity in a copied header or footer | Before | After | Proof |
|---|---|---|---|
| `w:bookmarkStart/@w:id` | copied verbatim, repeated per copy | fresh from `DocumentIdentifiers`, then preserved | A10, M8, M11 |
| `w:bookmarkStart/@w:name` and references to it in the part, the body, notes and comments | copied verbatim | fresh `MailMerge` name, joined to the importer's map | A10, M9 |
| `w:bookmarkStart/@w:id` defined in an imported note or comment, which is not a header or footer | fresh from the importer's map but not preserved, so a later body bookmark could take it | the fresh id is preserved | A13, M13 |
| References to the fragment's body, note or comment bookmarks | copied verbatim | the importer's map | A1, A5, M1 |
| `wp:docPr/@id` | repeated per copy, and within a part if repeated there | uniquified within the part, then fresh | A11, A12, M12 |
| `pic:cNvPr` and other non-visual drawing ids | repeated | fresh from `BodyIdentityState`, keyed by value as in the body | A11 |
| `w:sdtPr/w:id` | repeated | fresh from `BodyIdentityState` | A11 |
| `w14:paraId`, `w14:textId` | repeated | dropped | A11, M7 |
| Revision, move, permission and custom XML range ids | repeated | fresh, unoccupied in the package | A11, M10 |

Two drawings in one part that repeat a non-visual id keep one repeated new value, as the body remap does (`DESIGN/logs/rev2-proto-run3.log`, `I4`, `cNvPr ["2", "2"]`).

### Error order and atomicity

- Rule 1 now parses every freshly copied header and footer several times: through the drawing-id uniquifier, through `remap_fragment_xml_identities`, which uniquifies, scans and patches its own discarded copy, through the one patch, and through `fragment_marker_id_edits`. The fragment open already parsed them (`Document::from_bytes` at `:5811`, or the scoped read at `:5799-5809`), so XML errors are not newly reachable.
- One refusal becomes reachable for a header or footer copy: `document fragment {family} range {id} has incomplete or ambiguous ownership` (`field.rs:8102-8106`), for a permission, move or custom XML range whose start and end do not pair inside the part. The body and notes already refuse the same input. It is raised in the import, before any later field of the same record. A fragment that imported before can therefore now refuse. It is inventory, not an A-ID, because the rule and message are the body's and notes' existing ones and Rule 1 only extends them to the header and footer copies.
- The exhaustion messages of the identity allocators (`mail merge exhausted the bookmark name range`, `:14480`, the content control and non-visual drawing ranges, `:14496-14499`, the bookmark and drawing id ranges) count `u32` or `i32` ordinals and are unreachable in practice. They are inventory, not a testable promise.
- `rich mail merge story part {part} is missing` is unreachable: the importer passes a part it has just written, and section mode passes parts `referenced_header_footer_parts` found in the package.
- Rule 1 allocates new identities, so allocation after a header-bearing fragment shifts by that header's identities. Body bookmark names are unchanged in every P and R probe leg, whose headers define no bookmark (an equal `marks` list in `rev2-proto-run3.log` against `rev2-base-run1.log`). Where a header defines one (A10), later body names move.
- Everything happens on the staging candidate. A refusal leaves the template, the destination and every prospective output unchanged, as before.

### Output parity

Unchanged for every input whose fragments copy no header or footer and define no bookmark in an imported note or comment. Where a note or comment does define one, the only further effect is that a main-body authored bookmark that would have been renumbered onto that companion's id moves to the next free id (`canonicalize_bookmark_ids`, `document.rs:27439-27443`). The A13 import legs show it: body ids `0`, `2` where the predecessor gave `0`, `1`. The rich A13 legs are equal on both trees. Observed: the existing controls pass with equal outcomes on the predecessor and the combined revision 2 prototype, and the 19 digest lines the F-X316 test prints are equal (`DESIGN/logs/rev2-fixed-existing-*.log` against `base-existing-*.log`, the same `field.rs`, `document.rs` and test sources as HEAD).

A copied header or footer now changes bytes whenever it holds an identity, not only when it references a renamed bookmark. Word-written headers carry `w14:paraId`, so most copies change. The P14 template route is unchanged on both trees, and M3 turns it RED, so the fresh-copy guard is what keeps it unchanged.

One reuse outcome changes by design. Under a reuse policy, importing the same fragment twice reused the first copy's header on the predecessor (P10b). With Rule 1 the first copy's bytes no longer equal the source, so the second import copies its own header, `header1-merge-1.xml`, under its own names and identities.

### Semver

`rdocx` (published 0.17.0) gains no public item and changes no signature. The `document.rs` method is `pub(crate)`. Output changes where a fragment's copied header or footer holds an identity or a reference to a renamed bookmark. `mail_merge_sections_rich` returns where a fragment header defines a bookmark and it refused (A10), and the predecessor of F-X316 returned a wrong document there. `import_fragment` and region rows return where the same input refused before F-X316 too, and a header that repeats a drawing id inside itself returns in both methods where it refused (A12). A fragment whose footnote or comment defines a bookmark returns in section mode and region rows where it refused, and `import_fragment` keeps its ids distinct where it repeated one (A13). Every changed output previously held a dangling reference, a wrong reference or a repeated identity. One refusal becomes reachable: a copied header or footer whose permission, move or custom XML range does not pair inside the part now refuses with `document fragment {family} range {id} has incomplete or ambiguous ownership`, as the same range in the body or a note already does (Error order). That is a patch-level fix.

## Consumer map

Callers of the shared importer `import_fragment_content_with_state` (`:5783`), found from `import_rich_fragment` (`:5544-5562`) and `import_document_fragment_content` (`:5564-5591`):

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Rule 1, copied header and footer content receives fresh identities and its references follow | `Document::mail_merge_rich`, `Document::mail_merge_sections_rich` (`rename_all().with_style_reuse(true)`, `:5554`) | Importer, `freshen_copied_story`, `DocumentIdentifiers::preserve_bookmark_id` | Saved package, per-section resolution, identity distinctness across parts, `evaluate_fields` REF outcome |
| Same | `Document::import_fragment` (`document.rs:40202-40252`, its call at `:40224`) with the caller's policy, through `import_content_staged` (`document.rs:1575-1597`) | Same, with the fresh-copy guard under reuse | Same, and destination part bytes under reuse |
| Same, inherited | Python `Document.import_fragment` (`crates/rdocx-py/src/document.rs:14472-14489`) and `Document.insert_document` (`:14491-14520`, `for_insert_document`), which forward to native `import_fragment` | No binding code changes and no Python leg, under Q-F318-1. The companion loop reaches them through the same native call | Native evidence only, A5, A13 (c) and (f) |
| Same, by source | Building block creation and update from a fragment (`crates/rdocx/src/building_block.rs:505-530` and `:562-590`, importer calls `:523` and `:581`) into the glossary part. Both Rule 1 and the companion loop run there | Same importer and guard | Not exercised. The code path is the same, and no test authors a building block fragment with a mid-body section break |
| Unchanged, observed | Template repeat (`Document::render_template`, importer calls at `document.rs:53209` and `:53240`) | `reuse_equivalent`. A leaf header is reused, so the guard skips it. A repeated range whose header has relationships is refused before Rule 1 | P14, equal on both trees. M3 is RED there. T1, a `{% for %}` range whose footnote defines `NoteLoop`, renders on both trees with footnote bookmarks `4:NoteLoop`, `0:MailMerge1`, `1:MailMerge2`, ids distinct (`rev3-base-run1.log`, `rev3-proto-run1.log`). T1's repeated range holds no main-body bookmark, so preservation can move nothing in it, and T1 is unchanged. For template repeat in general, the Output parity boundary applies |
| Unaffected | Native `Document::insert_document` (`document.rs:51278-51307`) | `for_native_insert_document` sets `native_body_only` (`document.rs:1451-1455`), which skips every relationship import (`field.rs:5979-5983`) | Inventory only |
| Rule 2, later records' and region rows' header and footer copies follow the section or region rename | `mail_merge_sections_rich` records 2 and later, region rows in both rich methods | `remap_rich_record_companions`, `rich_shared_companions`, `header_footer_part_names`, `patch_story_bookmark_names` | Same as Rule 1 |
| Template-held headers and footers are shared | Same | `shared_stories` | Saved template header bytes |
| Main-body bookmark canonicalization | Every publication that calls `canonicalize_bookmark_ids` (`document.rs:27423`) | Ids are preserved only by the importer, for header, footer, note and comment copies, so other routes see no change | A10, A13, M8, M13, existing controls |
| Excluded | WASM, CLI | No route | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `mail_merge_rich(&self, data: &MailMergeData, formatter: Option<&mut dyn FnMut(&MailMergeFormatContext<'_>, &mut MailMergeFormattedText) -> Result<()>>) -> Result<Vec<Document>>` | A fragment header or footer naming the fragment's bookmark names that bookmark's merged name, `MailMerge1` for a one-bookmark fragment. A reference to a template bookmark is unchanged. Header-defined identities are fresh. Signature unchanged | `field.rs:5148-5190`, importer `:6487-6516`, `:6662-6684` | A1, A3, A10, A11 |
| `mail_merge_sections_rich`, same signature returning `Result<Document>` | Each record's header and footer copies name that record's own bookmarks and hold identities distinct from every other part | `field.rs:5194-5259`, `:7457-7624` | A2, A3, A4, A10, A11, A12 |
| `import_fragment(&mut self, destination: &ContentLocation, fragment: &DocumentFragment, policy: FragmentConflictPolicy) -> Result<()>` | Copied headers and footers name the import's renamed bookmarks and hold fresh identities under every policy. A reused destination part is byte-unchanged | `document.rs:40202-40252` | A5, A7, A10, A11 |
| Body region rows | Each row's copies name that row's bookmarks and hold fresh identities | F-X319 region call | A6, A10, A11 |
| `w:hdr` and `w:ftr` parts | The Rule 3 placement table | `:14532-14578`, `:15177`, `:15354-15431`, `:8003-8106` | A1, A10 to A12 |

## Dependency readiness

The backlog declares `**Depends on**: F-X316, F-X319` (`docs/hld/14-development-backlog.md:9434`). F-X316 is `done` since 64a40016 (`docs/sprints/BACKLOG.md:898`), and its plan records the approved local provider checkpoint for F-X319 and F-X318. F-X319 was approved at a524cfe3 as `.claude/plans/F-X319-design.md`, retitled "Keep region row fragment note and comment references in rich mail merge", integrated at 07975428 and closed by its local provider checkpoint at f32b593f, where `docs/sprints/BACKLOG.md:901` reads `done`. Both dependencies are therefore met.

This plan builds on F-X319's approved contract (`.claude/plans/F-X319-design.md`): its helper `rich_shared_companions` and its region call to `remap_rich_record_companions`. The approved plan differs from the custody draft the prototypes used only in title, status and approval note, so the prototypes built on `DESIGN/proto/field.f319.rs` compose with it. Approval of this plan does not mark F-X316 or F-X319 done.

Re-pin by content at the claim Base, after rebasing onto the integrated F-X319 and translating the d1d597b7 lines as Pins states: `field.rs:5231-5249`, `:5962-6012`, `:6404-6445`, `:6487-6516`, `:6662-6702`, `:6788-6796`, `:6869-6877`, `:6908`, `:7457-7489`, `:8003-8106`, `:8433-8509`, `:14532-14578`, `:18704-18760`, and `document.rs:6310-6344`, `:27423-27514`, `:28593-28598`, `:40202-40252`, `:53209`, `:53240`, read as cited, F-X319's helper and region call are present with the signatures above, and the test placement holds: at f32b593f `rich_section_merge_keeps_each_record_part_and_identity` is at `integration_test.rs:31171`, F-X319's `rich_region_row_companions_follow_renamed_bookmarks` at `:32869` and `fn form_tag` at `:33414`.

## Acceptance criteria

A new test `rich_merge_header_and_footer_copies_follow_renamed_bookmarks` in `crates/rdocx/tests/integration_test.rs`, directly after F-X319's `rich_region_row_companions_follow_renamed_bookmarks` (`integration_test.rs:32869` at f32b593f) and before `fn form_tag` (`:33414`). It defines locally the helpers the F-X316 test defines locally (`field`, `package_of`, `written`, `edit_part`, `record`, `data`, `merged`, `sections`, `attr_values`), as the probe does. The fixtures are the probe's `story_fragment`, `header_bookmark_fragment`, `header_identity_fragment`, `repeated_drawing_fragment`, `note_mark_fragment`, `comment_mark_fragment`, `shared_id_fragment`, `cross_fragment`, `decoy_body_fragment` and `decoy_header_fragment` and the two-import loop, and the reports are `story_report`, `identity_report`, `companion_ids_report` and `cross_report` (`DESIGN/probes/f318_f319_probe.rs`), each defined below.

- The story fragment for colour `c` and name `t` is a `Document::new()` after `set_header("hdr-c")`, `set_footer("ftr-c")` and `add_paragraph("body-c")`. Its header text is followed by `<w:fldSimple w:instr=" REF t \h ">` and `<w:hyperlink w:anchor="t">`, and its footer text by a complex `REF t \h` and `<w:hyperlink w:anchor="t">`. Its final `w:sectPr` is copied into the `w:pPr` of a new paragraph before it, a mid-body section break. A paragraph with `<w:bookmarkStart w:id="0" w:name="Target"/>`, text `target-c` and `<w:bookmarkEnd w:id="0"/>` is inserted first in the body.
- The header bookmark fragment is the story fragment for `Target` whose header text is followed by `<w:bookmarkStart w:id="7" w:name="HdrMark"/>`, text `hm-c`, `<w:bookmarkEnd w:id="7"/>` and a REF and anchor to `HdrMark`, with a body paragraph holding a REF and anchor to `HdrMark` inserted first.
- The header identity fragment is a `Document::new()` after `set_header_image` of a 2 by 2 PNG, `add_paragraph("body-c")` and `add_picture` of the same PNG. Before `</w:hdr>` it gets `<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr>` around a paragraph, a paragraph with `w14:paraId="1A2B3C4D"` and `w14:textId="77777777"` (the `w14` namespace declared on it), and a paragraph with `<w:ins w:id="9" w:author="F318" w:date="2026-01-01T00:00:00Z">`. The final `w:sectPr` is copied into a mid-body section break.
- The repeated drawing fragment is the header identity fragment with its header's picture paragraph repeated directly after itself, so the header holds two drawings with one `wp:docPr` id.
- The note mark fragment for tag `T` is a `Document::new()` after `add_footnote("note-T")` and `add_paragraph("body-T")` with `add_footnote_ref` of that note. The footnote text is followed by `<w:bookmarkStart w:id="5" w:name="NoteMark"/>`, text `nm-T`, `<w:bookmarkEnd w:id="5"/>`. The body gets, first, a paragraph with `<w:bookmarkStart w:id="0" w:name="Target"/>`, text `target-T` and `<w:bookmarkEnd w:id="0"/>`, then a paragraph with a REF and anchor to `NoteMark`.
- The comment mark fragment for tag `T` is a `Document::new()` after `add_paragraph("commented-T")` and `add_comment` over that paragraph's run with text `comment-T`. The comment text is followed by `<w:bookmarkStart w:id="6" w:name="CommentMark"/>`, text `cm-T`, `<w:bookmarkEnd w:id="6"/>`. The body gets the same `Target` paragraph and a paragraph with a REF and anchor to `CommentMark`.
- The shared-id fragment is the note mark fragment whose body `Target` bookmark takes id 5, the id its footnote's `NoteMark` has.
- The cross fragment for tag `T` is the story fragment for `Target` whose header text is followed by `<w:bookmarkStart w:id="7" w:name="HdrMark"/>`, text `hm-T`, `<w:bookmarkEnd w:id="7"/>` and a REF and anchor to `FtrMark`, and whose footer text is followed by `<w:bookmarkStart w:id="8" w:name="FtrMark"/>`, text `fm-T`, `<w:bookmarkEnd w:id="8"/>` and a REF and anchor to `HdrMark`. The footer-first variant swaps the adjacent `w:headerReference` and `w:footerReference` in every section of the main part.
- The two-import loop opens each fragment with `Document::from_bytes`, takes `DocumentFragment::from_range(&source, &start, &end, false)` over its whole body as A5 does, and calls `import_fragment` at `ContentLocation::end` of the destination body story with `FragmentConflictPolicy::rename_all()`.
- The body decoy fragment for tag `T` is the story fragment for `Target` with a paragraph `<w:bookmarkStart w:id="9" w:name="MailMerge1"/>`, text `decoy-T`, `<w:bookmarkEnd w:id="9"/>` inserted directly after the `Target` paragraph, so the fragment holds an original name of the fresh-name form.
- The header decoy fragment for tag `T` is the story fragment for `Target` whose header text is followed by `<w:bookmarkStart w:id="9" w:name="MailMerge1"/>`, text `hdecoy-T`, `<w:bookmarkEnd w:id="9"/>`.
- `companion_ids_report` lists the bookmark `id:name` pairs of `document.xml`, `footnotes.xml` and `comments.xml`, whether ids and names are each distinct across them, and every REF outcome.
- `cross_report` lists, per section, each REF and anchor of the header and footer parts that section references to a name that is not a main-body bookmark, `own` when one of those parts defines it and `dangling` otherwise, and then every REF outcome.
- `story_report` lists, per section, each simple REF, complex REF and anchor of the header and footer parts that section references as `own`, `other` or `dangling`, then every REF outcome of `evaluate_fields(&FieldEvaluationContext::default())` on the reopened document.
- `identity_report` lists, for the main part and every header and footer part, the bookmark `id:name` pairs, `wp:docPr` ids, `pic:cNvPr` ids, `w:sdtPr/w:id` values, `w:ins` ids and the count of `w14:paraId`. It then states whether bookmark ids, bookmark names, `wp:docPr`, content control and `w:ins` ids are each distinct across all those parts, then per section whether each body REF to a name the body does not define names a bookmark of a header that section references (`own-header`), then every REF outcome.
- Each leg is one string. One `assert_eq!` compares the vector of `(leg, outcome)` pairs. Every merge leg asserts the template's saved bytes are unchanged, as `merged` does.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Template `Body` field. Records red, green, blue, each `Body` the story fragment for `Target`. `mail_merge_rich` | Each output: `header1.xml` ref and anchor and `footer1.xml` cref and anchor `MailMerge1 own`. Evaluations `REF MailMerge1 \h => Resolved("target-c")` twice | Native rich, Rule 1 | Predecessor RED: `Target dangling`, `KeepStored`, not found. GREEN fixed (P7 rich) | none |
| A2 | Same through `mail_merge_sections_rich` | Section 0 `header1.xml` and `footer1.xml` `MailMerge1 own`, section 2 `header1-merge-1.xml` and `footer1-merge-1.xml` `MailMerge4 own`, section 4 `-merge-2` parts `MailMerge5 own`. Evaluations `target-red`, `target-green`, `target-blue`, twice | Native sections, Rules 1 and 2 | Predecessor RED: every reference `Target dangling`. GREEN fixed (P7 sections) | none |
| A3 | Template `<w:p><w:bookmarkStart w:id="0" w:name="Mark"/>` around `MERGEFIELD Name` `<w:bookmarkEnd w:id="0"/></w:p>` then `Body`. Records `Name` `name-c` and `Body` the story fragment for `Mark`. Both methods | Rich, every output `Mark own`, `Resolved("name-c")`. Sections: section 0 `Mark own`, section 2 `MailMerge4 own`, section 4 `MailMerge6 own`, evaluations `name-red`, `name-green`, `name-blue`, twice | Native rich and sections, Rule 2 | Rich GREEN on both, a control. Sections predecessor RED: sections 2 and 4 `Mark other`, every evaluation `name-red`. GREEN fixed (P8) | none |
| A4 | Seed `Document::new()` after `set_header("tmpl-hdr")`, header text followed by `REF Mark \h` and an anchor `Mark`. Template body: the A3 `Mark` paragraph, `Body`, and a paragraph whose `w:pPr` holds the seed's final `w:sectPr`. A3 records through sections | The template header part still holds `[("ref", "Mark"), ("anchor", "Mark")]`. Fragment headers: `header1-merge-1.xml` `Mark own` in section 0, `header1-merge-2.xml` `MailMerge4 own` in section 3, `header1-merge-3.xml` `MailMerge6 own` in section 6 | Shared exclusion | Template header GREEN on both. Fragment headers predecessor RED, `Mark other` in sections 3 and 6. GREEN fixed (P9) | none |
| A5 | Destination `Document::new()` with one paragraph. `DocumentFragment::from_range(&source, &start, &end, false)` over the whole body of the story fragment for `Target`, imported with `import_fragment` at `ContentLocation::end` of the destination body story. (a) red then green, `FragmentConflictPolicy::default()`. (b) red then green, `rename_all()`. (c) red twice, default | Each: section 0 `header1.xml` and `footer1.xml` `MailMerge1 own`, section 1 `header1-merge-1.xml` and `footer1-merge-1.xml` `MailMerge2 own`. Evaluations resolve (c: `target-red` both) | `Document::import_fragment`, Rule 1 | Predecessor RED: (a) and (b) `Target dangling` in both copies. (c) the second import reuses `header1.xml` and `footer1.xml`, `Target dangling`. GREEN fixed (P10, P10b) | none |
| A6 | Template `TableStart:Items`, `Body`, `TableEnd:Items`. Two records of two rows, each row's `Body` the story fragment for `Target`. Both methods | Rich: section 0 `header1.xml` `MailMerge2 own`, section 1 `header1-merge-1.xml` `MailMerge4 own`, footers likewise. Sections adds `header1-merge-2.xml` `MailMerge9 own` and `header1-merge-3.xml` `MailMerge10 own` | Region rows, Rules 1 and 2 through F-X319's call | Predecessor RED, `Target dangling`. GREEN fixed (P11) | none |
| A7 | Destination is the red story fragment opened as a document. The same red fragment imported at its body end with the default policy | Destination `header1.xml` and `footer1.xml` byte-equal to before the import and still naming `Target`. Every section references `header1.xml` and `footer1.xml`, so the imported sections' header and footer references resolve to the destination's `Target`, `other` for sections 1 and 2, and not to the import's renamed copy. That is the cost of the caller's reuse policy, which keeps the destination's part and the names its other sections use | Reuse guard | GREEN on both (P10c). Rejects M3 | none |
| A8 | Existing F-X316 test `rich_section_merge_keeps_each_record_part_and_identity`, run with `--nocapture` | Passes, its 19 digest lines equal to the predecessor's | Output parity | Observed equal on the revision 2 combined prototype (`DESIGN/logs/rev2-fixed-existing-integration.log`) | none |
| A9 | Existing controls, Test plan | Unchanged | All | Named in Test plan | Final gate |
| A10 | Template `Body` field. Records red, green, blue, each `Body` the header bookmark fragment. (a) `mail_merge_rich`. (b) `mail_merge_sections_rich`. (c) `import_fragment` twice, red then green, default and `rename_all`. (d) region rows, one record of two rows, both methods | Every leg returns, bookmark ids and names distinct across all parts, and every body REF to the header bookmark `own-header`. (a) each output `document.xml` `0:MailMerge1`, `header1.xml` `1:MailMerge2`, body `REF MailMerge2` resolves `hm-c`. (b) `document.xml` `0:MailMerge1`, `2:MailMerge7`, `4:MailMerge8`, headers `1:MailMerge2`, `3:MailMerge4`, `5:MailMerge6`, sections 0, 2 and 4 referencing `MailMerge2`, `MailMerge4`, `MailMerge6`. (c) `document.xml` `0:MailMerge1`, `2:MailMerge3`, headers `1:MailMerge2`, `3:MailMerge4`. (d) `document.xml` `0:MailMerge3`, `2:MailMerge6`, headers `1:MailMerge2`, `4:MailMerge5` | All importer consumers, Rules 1 and 3 | Predecessor: (a) GREEN on body ownership, RED on the unrenamed header `7:HdrMark`. (b), (c) and (d) RED, `error Other("duplicate bookmark id 7 in authored XML")`. GREEN fixed (`rev2-proto-run3.log`, `I1`) | none |
| A11 | Records red, green, blue, each `Body` the header identity fragment, the same four modes as A10 | Every leg: `wp:docPr`, content control and `w:ins` ids distinct across all parts, no `w14:paraId` in any copied header. (a) each output `document.xml` docPr `1`, `header1.xml` docPr `2`, cNvPr `2`, sdt `1`, ins `0`. (b) `document.xml` docPr `1`, `7`, `8`, headers docPr `2`, `4`, `6`, sdt `1`, `2`, `3`, ins `0`, `1`, `2`. (c) `document.xml` docPr `1`, `3`, headers docPr `2`, `4`, sdt `1`, `2`, ins `0`, `1`. (d) `document.xml` docPr `3`, `6`, headers docPr `2`, `5`, sdt `1`, `2`, ins `0`, `1` | All importer consumers, Rule 3 | Predecessor RED in (b), (c) and (d): docPr `2`, sdt `5`, ins `9` and one `w14:paraId` in every copy, `docPr distinct false`. (a) RED on `paraId 1`, sdt `5` and ins `9`. GREEN fixed (`I2`) | none |
| A12 | Records red, green, blue, each `Body` the repeated drawing fragment, through both methods | Each copy's two drawings receive two ids: rich `header1.xml` docPr `2`, `3`. Sections headers `2`, `3`, then `5`, `6`, then `8`, `9`, main `1`, `10`, `11`. All distinct | Rule 3 uniquify | Predecessor RED: both methods refuse, rich with `error Other("duplicate drawing id 2 in authored XML of part /word/header1.xml")` and sections with the same message for `/word/header1-merge-1.xml` (`rev2-base-run2.log`, `I4`). GREEN fixed (`rev2-proto-run3.log`, `I4`). Rejects M12 | none |
| A13 | Template `Body` field. (a) Records `a`, `b`, `c`, each `Body` the C1 note mark fragment, through both methods. (b) A region with two rows `d`, `e`, both methods. (c) `import_fragment` of `f` then `g` with `rename_all`. (d) to (f) the same three with the C2 comment mark fragment. (g) Records `a`, `b`, `c`, each `Body` the shared-id fragment, both methods. `companion_ids_report` | Every leg returns with ids and names distinct and every REF resolving to its own companion text. (a) sections: `document.xml` `0:MailMerge1`, `2:MailMerge7`, `4:MailMerge8`, `footnotes.xml` `1:MailMerge2`, `3:MailMerge4`, `5:MailMerge6`, evaluations `nm-a`, `nm-b`, `nm-c`. Rich: each output `0:MailMerge1` and `1:MailMerge2`. (b) `document.xml` `0:MailMerge3`, `2:MailMerge6`, `footnotes.xml` `1:MailMerge2`, `4:MailMerge5`, `nm-d`, `nm-e`. (c) `document.xml` `0:MailMerge1`, `2:MailMerge3`, `footnotes.xml` `1:MailMerge2`, `3:MailMerge4`, `nm-f`, `nm-g`. (d) to (f) the same ids and names in `comments.xml` with `cm-` texts. (g) rich: each output `document.xml` `1:MailMerge1`, `footnotes.xml` `0:MailMerge2`, `nm-` resolved. Sections: `document.xml` `3:MailMerge1`, `4:MailMerge7`, `5:MailMerge8`, `footnotes.xml` `0:MailMerge2`, `1:MailMerge4`, `2:MailMerge6`, `nm-a`, `nm-b`, `nm-c` | Importer, every consumer, Rule 1 | Predecessor: rich GREEN, a control. Sections and region RED, `error Other("duplicate bookmark id 1 in authored XML")`. Import RED, body ids `0`, `1` and companion ids `1`, `3`, `ids distinct false`, both REFs `KeepStored`. (g) RED in both methods, rich included, `error Other("duplicate bookmark id 0 in authored XML")`: the value-keyed map gives the body and note bookmarks one new id. GREEN fixed (`DESIGN/logs/rev21-base-run1.log`, `rev21-proto-run1.log`, C1 and C2, `rev3-base-run1.log`, `rev3-proto-run1.log`, C3). Rejects M13 | none |
| A14 | Records `a`, `b`, `c`, each `Body` the cross fragment, (a) header first and (b) footer first, through both methods. `cross_report` | Both orders, every leg: the header's `FtrMark` reference and the footer's `HdrMark` reference `own`, renamed to that record's names, and every REF resolving to its `hm-`, `fm-` or `target-` text. (a) rich `footer1.xml` `MailMerge2 own`, `header1.xml` `MailMerge3 own`, evaluations in order `fm-T`, `target-T`, `hm-T`, `target-T`. Sections: section 0 `footer1.xml` `MailMerge2`, `header1.xml` `MailMerge3`, section 2 `footer1-merge-1.xml` `MailMerge5`, `header1-merge-1.xml` `MailMerge6`, section 4 `footer1-merge-2.xml` `MailMerge8`, `header1-merge-2.xml` `MailMerge9`, all `own`, evaluations `fm-a`, `target-a`, `fm-b`, `target-b`, `fm-c`, `target-c`, `hm-a`, `target-a`, `hm-b`, `target-b`, `hm-c`, `target-c`. (b) the same with the header and footer names swapped: rich `footer1.xml` `MailMerge3`, `header1.xml` `MailMerge2`, sections `MailMerge3` and `MailMerge2`, `MailMerge6` and `MailMerge5`, `MailMerge9` and `MailMerge8` for footer and header, same evaluation order | Rule 1, all parts joined before any patch | Predecessor: rich GREEN on the cross references, which keep their unrenamed names, and RED on `Target`. Sections RED, `error Other("duplicate bookmark id 7 in authored XML")`. GREEN fixed (`rev3-base-run1.log`, `rev3-proto-run1.log`, X1 and X2, equal on `rev4-proto-run1.log`). Rejects M14, which patches each part with the importer's map as it stood before any copied part's definitions were joined | none |
| A15 | Records `a`, `b`, `c`, each `Body` (1) the body decoy fragment and (2) the header decoy fragment, through both methods, and the two-import loop with tags `f`, `g` and `rename_all`. `story_report` | Every header and footer REF and anchor resolves to its own record's or import's `target-T`, never to `decoy-T` or `hdecoy-T`. (1) rich each output REF `MailMerge1` `target-T` twice. Sections REF `MailMerge1`, `MailMerge7`, `MailMerge9` resolving `target-a`, `target-b`, `target-c`, listed twice. Import `MailMerge1` `target-f`, `MailMerge3` `target-g`, listed twice. (2) the same with sections `MailMerge1`, `MailMerge7`, `MailMerge8` | Rule 1, exactly one application | Predecessor RED: (1) every REF `KeepStored`, `REF target Target was not found`. (2) rich the same, sections and import `error Other("duplicate bookmark id 9 in authored XML")`. Revision 3 RED for record 1 and the first import: `decoy-a`, `decoy-f`, `hdecoy-a`, `hdecoy-f` (`rev4-r3-run1.log`). GREEN fixed (`rev4-proto-run1.log`, K1 and K2). Rejects M15 | none |

Semantic predecessor RED: A1, A2, the section legs of A3, the fragment headers of A4, A5, A6, A10, A11, A12, the section, region and import legs of A13, A13 (g), A14 and A15. Rich A3, the template header of A4, A7, A8, A9, A10 (a) body ownership and the rich legs of A13 (a) and (d) are controls, GREEN on both. The test uses only public API present at d1d597b7, so it compiles on the predecessor. If a control differs on the predecessor, stop and revise this plan.

Backlog promises: header and footer references renamed with the importer's map (A1, A5), the section remap follows later records' header and footer copies (A2, A3, A4), in `mail_merge_rich` and `mail_merge_sections_rich` alike (A1 to A3), fresh identities for copied header and footer content, so a header-defined bookmark no longer refuses with a duplicate id and copies no longer repeat drawing ids (A10 to A12), bookmarks defined in imported notes and comments kept distinct under Q-F318-6 (A13), references between copied parts in either order (A14), each copied part patched exactly once (A15), existing carriers with predecessor RED and fixed GREEN (Test plan), independent review and its own labelled commit (checklist), harness unchanged (Hash harness), no new public API, file or module (Approach, Semver).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Header and footer, simple and complex REF, anchor, rich and sections, one and three records | Every reference names its own section's bookmark | No importer step (M1), header only (M5, M6) |
| C2 | Fragment bookmark and template bookmark targets | Template targets resolve per record in sections | No record-level patch (M2) |
| C3 | Template-held header referenced from every record | Unchanged bytes | No shared exclusion (M4) |
| C4 | `import_fragment` under default and `rename_all`, different and equal fragments, a destination already holding an equal header, the template route | Fresh copies change, a reused destination part is untouched | No fresh-copy guard (M3), RED in A7 and in the P14 template leg |
| C5 | Region rows under both methods | Each row's copies follow | A fix that patches section records but not region rows |
| C6 | Header-defined bookmarks under all importer consumers | Distinct ids and names, body references follow | Revision 1's names-only Rule 1 (M11), no preserved ids (M8), no name join (M9) |
| C7 | Header drawing, non-visual, content control, paragraph and annotation ids, one and two drawings in a part | Distinct across parts and within a part | Paragraph ids kept (M7), annotation ids kept (M10), no uniquify (M12) |
| C8 | Inputs without copied headers and without bookmarks defined in imported notes or comments | Byte-identical output | Any change outside copied header and footer parts and the companion id rule |
| C9 | Bookmarks defined in imported notes and comments, rich, sections, region rows and `import_fragment` | Distinct ids, every REF resolving | Header-only preservation (M13) |
| C10 | A header referencing a footer bookmark and the footer referencing a header bookmark, with the header listed first and with the footer listed first | Both references resolve in both orders | Patching before every definition is joined (M14) |
| C11 | Original names of the fresh `MailMerge` form, in the body and in the header | References resolve to the bookmark they named before the merge | Patching a part twice (M15) |

Omitted axes: first-page and even-page header variants are separate parts of the same relationship types, so they take the same branch. A header reached from a section break inside a block content control is found by `referenced_header_footer_parts(.., true)`, the discovery field evaluation uses. Comment ranges cannot occur in headers. WASM and CLI expose neither method.

## Rejected alternatives

- Add copied headers and footers to `identity_xml`. The map is value-keyed, so a header drawing or bookmark that shares a value with a body one would receive the body's new id.
- Count live header bookmark ids as occupied inside `canonicalize_bookmark_ids`, as drawing canonicalization does. It changes a canonicalization every publication runs, for a fault only this importer creates.
- Freshen header identities in Rule 2 too. Each record's copies already hold distinct identities from Rule 1, so a second freshening only renumbers.
- Patch headers and footers inside `copy_fragment_part`. It is shared by the note relationship copies and the nested closure and runs before the identity map exists.
- Detect record-owned headers by their `-merge-N` part names. Record 1's copy keeps its source name when the template has none (`header1.xml` in A2).
- Gate Rule 1 to rich merge with a policy flag. Q-F318-1 chose every consumer.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `rich_merge_header_and_footer_copies_follow_renamed_bookmarks` in `crates/rdocx/tests/integration_test.rs`, after F-X319's test | A1 to A7, A10 to A15 |
| local scoped | regression | Predecessor: export the claim Base with only the new test added, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test integration_test rich_merge_header_and_footer -- --nocapture` | RED at the single equality, the legs named in Semantic predecessor RED |
| local scoped | regression | Fixed source, same command | GREEN |
| local scoped | regression | Mutants on the fixed source, applied in place in one target with the mutated sha256 recorded and a verified restore. M1 skip the allocation loop over `copied_stories`. M2 remove the header loop in `remap_rich_record_companions`. M3 replace the fresh-copy guard by `part_map.contains_key(&source_part)`. M4 drop the `shared_stories` exclusion. M5 importer list `[rel_types::HEADER]` only. M6 `header_footer_part_names` over `[true]` only. M7 pass `false` for paragraph ids in `allocate_copied_story`. M8 drop the `preserve_bookmark_id` loop in `allocate_copied_story`. M9 drop the join of each part's own names into the importer's map. M10 drop `freshen_fragment_marker_ids` from the patch loop. M11 replace the identity allocation by the revision 1 names-only patch. M12 drop the explicit `uniquify_drawing_ids_in_xml` in `allocate_copied_story`. M13 drop the loop that preserves the ids of note and comment copies (`DESIGN/proto/mutant-rev21-M13-no-companion-preserve.diff`, mutated sha256 f1f04a16). M14 patch each part before every definition is joined, with the importer's map as it stood before the allocation loop (`DESIGN/proto/mutant-rev4-mutant-R4-M14-patch-before-all-joined.rs.diff`, mutated sha256 2b6af15e). M15 restore revision 3's second pass, patching each part a second time with the joined map (`DESIGN/proto/mutant-rev4-mutant-R4-M15-patch-twice.rs.diff`, mutated sha256 ccc9ac68) | M1 RED in at least A1, A2, A5, A6, A10, A11, A12. M2 RED in at least A2, A3 sections, A4, A6, A10 (b) and (d). M3 RED in at least A7. M4 RED in at least A4. M5 RED in at least A1, A5, A10, footers `Target dangling`. M6 RED in at least A2, A3 sections, A4, A6. M7 RED in at least A11, `paraId 1`. M8 RED in at least A10 (b) to (d). M9 RED in at least A10, body references not own. M10 RED in at least A11, ins ids repeated. M11 RED in at least A10, A11, A12. M12 RED in at least A12. M13 RED in at least the A13 section and region legs, which refuse with `duplicate bookmark id 1`, the A13 import legs, which return with `ids distinct false` and `KeepStored` REFs, and the I3 probe leg. M14 RED in at least A14 (a) and (b). M15 RED in at least A15 (1) and (2). M1 to M12 were observed on the revision 2 combined prototype (`DESIGN/logs/rev2-mutant-*.log`, `DESIGN/logs/rev2-mutants-red-legs.txt`, mutated sha256 in `DESIGN/logs/mutants-summary.txt`). M13 was observed on the revision 2.1 prototype, which differs from revision 2 only in the companion loop and doc comment (`DESIGN/logs/rev21-mutant-M13-no-companion-preserve.log`). M1, M7, M8, M9, M10, M12, M14 and M15 were observed again on the revision 4 prototype, each RED in its listed legs (`DESIGN/logs/rev4-mutant-R4-*.log`, `DESIGN/logs/rev4-mutants-red-legs.txt`, mutated sha256 in `DESIGN/logs/mutants-summary.txt`). M15 is RED only in A15 and M14 only in A14. M2 to M6 and M13 touch code that revision 4 does not change. M11 is kept as observed on revision 2. A mutant RED in more legs than listed is not a deviation |
| local scoped | regression | Existing controls on predecessor and fixed: `cargo test -p rdocx --test regression_test -- mail_merge rich_merge fragment header` (66), `cargo test -p rdocx --test integration_test -- template_merge_and_typed_insert rich_merge mail_merge rich_section_merge rich_region_row_companions fragment --nocapture`, `cargo test -p rdocx --lib -- rich_mail_merge mail_merge fragment` (16) | Same outcomes on both. The F-X316 test's 19 digest lines equal. The `rich_region_row_companions` filter runs F-X319's test, which F-X318 changes through `rich_shared_companions` and `remap_rich_record_companions`. Expected integration counts on the claim Base: 13 passed and 1 ignored on the predecessor side with the new test absent, which is the 12 observed in the design exports plus F-X319's test, and 14 passed and 1 ignored on the fixed side, where the `rich_merge` filter also selects the new test. The design exports before revision 4 predate F-X319's test, so they observed 12 and 1 ignored on both sides (`DESIGN/logs/rev2-fixed-existing-*.log`, `rev21-fixed-existing-*.log`, `rev3-fixed-existing-*.log`). With the canonical f32b593f `integration_test.rs`, the revision 4 prototype passes 13 with 1 ignored, F-X319's test included, and the 19 digest lines equal (`DESIGN/logs/rev4-fixed-existing-integration-f319test.log`). F-X319's probe legs, 21 `PROBE O` and `PROBE R` lines, are identical on the F-X319-alone and the F-X318 prototypes (`f319-alone-run3.log`, `rev21-proto-run1.log`) |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo check -p rdocx --all-targets`, `cargo clippy -p rdocx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass. `cargo clippy -p rdocx --lib -- -D warnings` and `rustfmt --check` passed on the prototype (`DESIGN/logs/rev2-proto-clippy.log`, `rev21-proto-clippy.log`, `rev21-proto-fmt.log`) |
| final sprint | risk rider | `/verify --full`, including step 10, Packaging, workspace tests with `--exclude rdocx-py --exclude rpptx-py`, the Python suite, the hash harness | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the rich merge paragraph, after "rewrites main-body relationship ids to the new document scope." (`:2181-2182`): "A header or footer part copied for a section break inside the fragment receives fresh bookmark, content control, drawing and annotation identities of its own and loses its paragraph ids, and its REF fields and anchors name the fragment's renamed bookmarks. References elsewhere in the fragment, including in another copied header or footer, to a bookmark the header or footer defines follow its new name. A destination part reused as equivalent is left unchanged, so the imported section's references through it resolve to the destination's bookmarks. Bookmarks defined in the fragment's notes and comments keep ids distinct from every body bookmark."
- Same paragraph, "REF fields and anchors in the notes and comments they imported follow those renamed bookmarks" (`:2191-2193`) becomes "REF fields and anchors in the header and footer parts, notes and comments they imported follow those renamed bookmarks". F-X319's sentence on region rows gains "header and footer parts," before "notes and comments" in the same way.
- `docs/hld/10-bindings-spec.md`, the `Document::import_fragment` paragraph, after "remaps conflicting identities in one package-authoritative transaction." (`:1819-1820`): "A header or footer part copied for a section break inside the fragment receives fresh identities of its own, and its REF fields and anchors follow the fragment's renamed bookmarks. Bookmarks defined in the fragment's notes and comments keep ids distinct from the destination's body bookmarks."
- `docs/hld/14-development-backlog.md`: none by this story. The HLD 04 and HLD 10 sentences above are the implementer's edits. Proposed for the INT to apply at approval, under its decision relayed with design contract pass 2: the F-X318 text at `:9438` gains, after its Q-F318-2 sentence, "Under the INT decision of 2026-11-13 it also keeps bookmark ids defined in imported notes and comments distinct from body bookmarks, so a fragment whose footnote or comment defines a bookmark no longer refuses with a duplicate bookmark id in section mode or region rows, or repeats a bookmark id through `import_fragment`." The registered title no longer covers the story. Proposed title: "Give rich mail merge header and footer copies fresh identities and keep imported bookmark ids distinct", matching the commit subject below. The INT changes it in all six carriers: the heading in `docs/hld/14-development-backlog.md:9430`, `docs/sprints/BACKLOG.md:900`, `docs/sprints/SPRINT_PLAN.md`, `docs/sprints/CURRENT_SPRINT.md`, this plan's own H1, and `features.F-X318.title` in `.claude/scratch/S96.1-run.json`.

## Risk routing

- **Shared semantic behavior with multiple consumers** (`.claude/skills/differential-testing.md`, Composition and discriminating fixtures): one importer rule observed through `mail_merge_rich`, `mail_merge_sections_rich`, region rows and `Document::import_fragment`, at save, reopen and field evaluation (A1 to A7, A10 to A12). Template repeat compared unchanged (P14).
- **Grammar, scope, compatibility mode or empty collection**: header and footer, simple and complex fields, fragment and template targets, every identity kind a header can hold, one and many records, rename and reuse policies (C1 to C8).
- **Public API of a published crate**: no item added and no signature changed. Behaviour changes as Semver records. Python `import_fragment` and `insert_document` inherit the native change without binding code. Final gate `/verify --full` step 10, Packaging, already in the sprint union.
- **Identifier allocation shared with every publication**: the new `DocumentIdentifiers::preserve_bookmark_id` is called only by Rule 1. The existing controls, which cover bookmark canonicalization through the F-X316 test and the regression filters, are unchanged.
- Not triggered: no parser or serializer, unit, layout, crate edge, trait, generic, module, file, flag or binding.

## Hash harness

Unchanged. `scripts/hash_harness.py` runs only `crates/rdocx/examples/generate_all_samples.rs` (`scripts/hash_harness.py:319-330`). That example calls no merge, fragment import, building block or template method (`grep -n "mail_merge\|import_fragment\|render_template\|building_block\|insert_document" crates/rdocx/examples/generate_all_samples.rs` finds nothing). Its section 11 calls `Document::append` (`:662-668`), which goes through `append_document_content` (`crates/rdocx/src/document.rs:51352-51363`) and not through the fragment importer. `preserve_bookmark_id` has no other caller. Byte evidence for the changed routes is A8, equal to the predecessor.

## Implementation checklist

- [x] Confirm F-X316 and F-X319 are `done` or covered by an approved dependency-prefix checkpoint, and complete every re-pin in Dependency readiness
- [x] Predecessor RED: the new test alone on an export of the claim Base, own target, failure diff recorded. Stop and revise if a control differs
- [x] Product: Rules 1 to 3, including the companion bookmark loop, in `crates/rdocx/src/field.rs` and `DocumentIdentifiers::preserve_bookmark_id` in `crates/rdocx/src/document.rs`, as Approach shows
- [x] GREEN on the fixed source, then M1 to M15 with mutated sha256 and verified restore
- [x] Existing controls, exits, counts and the F-X316 digest comparison from the runs
- [x] HLD 04 and HLD 10 sentences
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X318, give rich mail merge header and footer copies fresh identities and keep imported bookmark ids distinct`, with `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every promised operation has an entry point and an A-ID. Rule 1, allocating every part before one patch each, is invoked through `mail_merge_rich` (A1, A3, A10, A11, A14), `mail_merge_sections_rich` (A2, A10 to A12) and `Document::import_fragment` (A5, A7, A10, A11, A15). Rule 2 is invoked through `mail_merge_sections_rich` (A2, A3, A4) and region rows in both methods (A6, A10 (d)). Each identity kind the body remap covers has a placement row and a proving A-ID (Rule 3), and bookmark ids defined in note and comment copies are A13 under Q-F318-6. No public operation is added. Python `import_fragment` and `insert_document` forward to native `import_fragment`, and Q-F318-1 decided no Python leg. WASM and CLI expose neither route. The helper signatures are defined once, in Approach. Every publisher of the stale state was searched by behaviour: each place that renames or allocates identities during or after a copy, the importer's identity map (`:6662-6684`), the section remap (`:5240-5249`), the region remaps (`:5476`, `:8913`) and the main-body bookmark canonicalization (`document.rs:27423-27514`). Table row regions cannot import a fragment (`:8788-8792`). No cached projection, XML placement change, numeric rule or performance budget is involved. Mutants M1 to M15 each name a rejecting A-ID and were observed. The plan stays a draft until an independent contract pass finds it closed and the INT approves it. Approval does not mark F-X316 or F-X319 done.

## Findings outside scope

Logged under the answer to Q-F318-5. Not repaired by F-X318 and not promised by any A-ID. The revision 2 note bookmark finding (I3) is in scope under Q-F318-6 and is A13.

- Template repeat, equal on both trees (P14, `DESIGN/logs/base-run3.log`, `f318-proto-run2.log`, `rev2-proto-run3.log`). A `{% for %}` range whose section break references a header that holds a picture refuses with `Other("invalid template: expanded owner has no prepared source provenance")`. With a text-only header, the header is shared by both copies and its `REF Loop` dangles, and the saved main part holds two `w:name="MailMerge1"` values, not investigated further.

## Open questions

Provisional IDs. The INT answered every question on 2026-11-13. Q-F318-1, Q-F318-2, Q-F318-4 and Q-F318-5 are recorded on canonical. Q-F318-6 is recorded at approval.

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F318-1 | F-X318 Rule 1, A5, A7, Consumer map | Repair in the shared importer for every consumer with no Python leg (A), add a Python leg (B), or gate to rich merge (C). Recommendation A | Answered, A. "F-X318 repairs the shared fragment importer for every consumer, with no separate Python leg", e430ac35, `docs/sprints/CURRENT_SPRINT.md:325` |
| Q-F318-2 | F-X318, F-X316 | Header-defined bookmark ids refuse in section mode (P12), and copied headers repeat drawing ids (P13). Register a new F-ID (A) or fold into F-X318 (B). Recommendation A | Answered, B. "the INT folds them into F-X318, which assigns fresh identities to copied header and footer content as well as renaming its references", 38ba5ee8, `docs/sprints/CURRENT_SPRINT.md:323`, and `docs/hld/14-development-backlog.md:9430-9438`, size L. Applied as Rules 1 and 3 and A10 to A12 |
| Q-F318-4 | F-X318, F-X319 | F-X319 first and a dependency of F-X318 (A), or independent (B). Recommendation A | Answered, A. "F-X319 is claimed and integrated before F-X318, and F-X318 depends on F-X319", e430ac35, `docs/sprints/CURRENT_SPRINT.md:325`, and `docs/hld/14-development-backlog.md:9434` |
| Q-F318-5 | Template repeat, outside F-X318 | Log the P14 template behaviours for triage. Recommendation: log them | Answered, logged. "The template range behaviours seen in the F-X318 probes and a template-held note on a region row that names a bookmark inside the region are logged as findings outside both stories", e430ac35, `docs/sprints/CURRENT_SPRINT.md:325`. Logged under Findings outside scope |
| Q-F318-6 | F-X318 A13, M13, F-X316 | Bookmarks defined in imported note and comment copies collide with later body bookmarks (I3, C1, C2), by the mechanism Rule 1 fixes for headers. (A) Log it and register a new F-ID. (B) Fold it into F-X318 with its own A-ID and mutant. Recommendation B | Answered, B. "fold it into F-X318", the INT answer of 2026-11-13, relayed by the coordinator in its message asking for revision 2.1. The INT records it on canonical when it approves this plan. Applied as the companion bookmark loop, A13 and M13 |

## INT approval, 2026-11-13

The claude INT approves revision 4 (sha256 2ec8ffed) after design contract passes 1 to 3, the last with 0 defects, 0 smells and 6 nitpicks (`.claude/reviews/F-X318-design-contract-pass-3.md`, sha256 4c35c859). Q-F318-6 is recorded here as answered B, fold it into F-X318. At approval the INT applied the title to all six carriers and the backlog sentence to `docs/hld/14-development-backlog.md`. Following pass 3 N4, the applied sentence says the refusal is gone in either rich merge method, because the shared-id case A13 (g) also refused in `mail_merge_rich`. The other pass 3 nitpicks are left for the implementer: N1, the consumer map still names `freshen_copied_story`, which revision 4 removed. N2, revision 3 was RED for every `mail_merge_rich` output, not only record 1. N3, re-pin by content the anchors F-X319 rewrote. N5, the carrier lines. N6, cite the passing revision 4 lint logs and count 166 changed lines. Pass 3 also saw `evaluate_fields` refuse a synthetic first-page header retyped as even, on the unmerged source too. That is outside this story and is logged as a finding.

Checklist note, 2026-11-13, claude INT at batch integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f318-impl-1`. Predecessor RED reproduced the design run on all 68 Base legs, the fixed source passed all 74 legs, and M1 to M15 ran in place against a saved fixed file with a verified restore. Microscope pass 1 found a region rows test gap, closed with two A4 region legs that the reviewer's X7 mutant turns RED, and pass 2 ended at 0 defects and 0 smells. The pass 2 deviations are accepted: no `type_complexity` allow on `allocate_copied_story`, and the unreachable missing part message reads `document fragment story part {part} is missing`. Before the squash the INT built the merge-tree of canonical and the worker head, which carries F-X301, and strict rdocx lint plus the rich merge, F-X301, regression and lib filters passed on it (`logs/int-composed`).

## Local provider checkpoint, 2026-11-13

The claude INT records the scoped local gate as passed at integration. No S96.1 story names F-X318 as a dependency, so this checkpoint only closes the story locally under the run-sprint route. It actually passed predecessor RED and fixed GREEN on 74 legs, mutants M1 to M15 and the reviewer's X7, the regression, integration and lib controls with the F-X316 digests equal, strict lint, format and prose, a hash harness with 49 entries matching, independent microscope passes 1 and 2 ending at 0 defects and 0 smells, and an INT build of the composed tree with F-X301. The source is integrated at `20a0a684`, the squash of the reviewed worker head `e075e221`. Every final sprint obligation stays pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
