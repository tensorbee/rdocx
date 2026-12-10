# F-X316, Keep each record's images and fragment parts in rich section mail merge

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X315
**Test gate**: regression

Approved by the claude INT on 2026-11-12 after design contract passes 1 (`.claude/reviews/F-X316-design-contract-pass-1.md`, 0 defects, 7 smells, 5 nitpicks), 2 (`-pass-2.md`, 0 defects, 1 smell, 5 nitpicks) and 3 (`-pass-3.md`, 0 defects, 0 smells, 1 nitpick). Revision 3 (sha256 4c257597) is pinned at bc369bff. Pass 3 nitpick applied here: the HLD 10 sentence splits after the `{owner}` definition. Q-S961-INT-28 is recorded in `docs/sprints/CURRENT_SPRINT.md` in this approval commit. Claim waits for F-X315 to be done or covered by a provider checkpoint, and the F-X314 rerun list in Dependency readiness applies to whichever of F-X314 and F-X316 integrates second.

Draft revision 1 of 2026-11-12, written under `/design F-X316 --draft`. The user directed the INT to handle candidate C1 (Q-S961-INT-21), registered at a8380ff1 (`docs/hld/14-development-backlog.md:9407-9417`). The reproduction is `~/rdocx-temp-custody-20261112/s961-candidate-bugs-1` (`REPORT.md`, `probe_c1.rs`, `run1_c1.log` to `run7_c1_zip_inspect.log`), run on an export of b7592a36.

Draft revision 2 of 2026-11-12 answers design contract pass 1 (`DESIGN/F-X316-design-contract-pass-1.md`, 0 defects, 7 smells, 5 nitpicks) by finding ID. Revision 1 is kept as `DESIGN/F-X316-design.rev1.md` (sha256 9d3a829a).

| Finding | Where answered | How |
|---|---|---|
| S1 | Error order, Open questions | Q-S961-INT-28 is decided, option A, and replaces the provisional Q-F316-1 |
| S2 | Error order, A7 (e) and (f) | The refusals of the importer's rename branches are declared reachable for record 2 and later, the same class as exhaustion. Two are observed |
| S3 | Dependency readiness | `add_attribute_value_edit` and the numbering closure join the F-X314 overlap. The rerun covers A4 (c), A4 (d) and A6 (a) and re-records the A6 (a) and A8 (c) digests |
| S4 | A6 (b), Test matrix C5, Test plan M6 | Three-record names pinned. The in-loop remap is mutant M6, observed to give other names |
| S5 | Output parity, A1, A3, A5 | `canonicalize_all_drawing_ids` is named as the renumbering step. Drawing id distinctness is asserted |
| S6 | A3 (b) | Three chart fragments, each with an embedded workbook, reach the nested closure under `-merge-N` names |
| S7 | HLD impact | The HLD 10 exhaustion sentence gains the later-record case and the fragment message |
| N1 | Problem | The detached clone cause is labelled a hypothesis |
| N2 | HLD impact | "receive distinct relationship ids and part names" |
| N3 | A5 | Document order fixed, merged picture before held picture |
| N4 | Test plan | "RED in at least" for every mutant |
| N5 | Omitted axes | Named `MailMergeData.sources` regions |

New evidence for revision 2: `DESIGN/probes/probe_f316e.rs` on both exports (`DESIGN/logs/f316e-{base,proto}-run3.log`, earlier runs 1 and 2 are superseded drafts of the same probe), and the in-loop remap mutant M6, an APFS clone of the `proto` export at `/private/tmp/s961-f316-f317-design-export/m6inloop` with its own target `/private/tmp/s961-f316-f317-design-target/m6inloop` (`DESIGN/logs/f316-m6-inloop.diff`, `DESIGN/logs/f316b-m6inloop-run1.log`, which shows `rdocx` compiled from the `m6inloop` path). Pins rechecked at ce801eb3. Between a8380ff1 and ce801eb3 only files under `.claude/plans/` and `.claude/reviews/` and two lines of the F-X317 entry in `docs/hld/14-development-backlog.md` changed. Every product, test, HLD 04, HLD 10 and F-X316 backlog pin below therefore holds at ce801eb3.

Draft revision 3 of 2026-11-12 answers design contract pass 2 (`DESIGN/F-X316-design-contract-pass-2.md`, sha256 b1439ca7, 0 defects, 1 smell, 5 nitpicks) by finding ID. Revision 2 is kept as `DESIGN/F-X316-design.rev2.md` (sha256 68d095fd). No pin, A-ID outcome or approach changed.

| Finding | Where answered | How |
|---|---|---|
| S1 | A7 (f) | The fixture now places the comment directly after the chart part's XML declaration when it has one, otherwise at its first byte, so a literal implementation stays well-formed. The authored part has no declaration: the first `probe_f316e.rs` draft unwrapped `text.find("?>")` and panicked on `None` (`DESIGN/logs/f316e-proto-run2.log`, `probe_f316e.rs:277:41`), and run 3 then placed the comment at byte 0 through `map_or(0, ..)`. The observed one-record `returned` and two-record refusal were made on that placement |
| N1 | Open questions | The answered row notes that the INT records Q-S961-INT-28 in `docs/sprints/CURRENT_SPRINT.md` in the approval commit. The decision itself is unchanged |
| N2 | Dependency readiness | The style rename splice is cited at HEAD `field.rs:7505`, with the F-X314 pin `:7173` kept as historical |
| N3 | Error order | The three counter loops are named unreachable in practice, inventory only |
| N4 | HLD impact | The HLD 10 sentence names the destination owner part generically |
| N5 | A8 (d) | The template is the `Body` field template of A3 (b) |

Pins: canonical `sprint/s96.1` at a8380ff1. Every line cited below was read at a8380ff1. Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f316-f317-design-1` (called `DESIGN` below). Two `git archive a8380ff1` exports were built read-only under `/private/tmp/s961-f316-f317-design-export/{base,proto}` with targets under `/private/tmp/s961-f316-f317-design-target/{base,proto}`, toolchain 1.97.1, `--locked --offline --jobs 2`. `base` is the predecessor with probe tests added. `proto` adds the product change this plan specifies (`DESIGN/logs/f316-proto.diff`), so every fixed-source claim below is an observed prototype result, not only a source reading. The probes are `DESIGN/probes/probe_f316.rs`, `probe_f316b.rs`, `probe_f316c.rs` and `probe_f316d.rs`, with logs `DESIGN/logs/f316-{base,proto}-run4.log`, `f316b-*-run1.log`, `f316c-*-run1.log`, `f316d-*-run1.log`, the digest lists `f316-{single-image,text-identities,two-images}-{base,proto}.txt`, the two-image main part diff `f316-two-images-diff.txt` and the saved outputs in `DESIGN/outputs/{base,proto}`. The prototype is evidence only and is not a product change.

## Problem

`Document::mail_merge_sections_rich` (`crates/rdocx/src/field.rs:5188-5212`) runs `self.mail_merge_rich(data, formatter)?` (`:5197`), which stages each record into its own `self.clone_for_staging()` (`:5160`), then calls `combine_mail_merge_sections` (`:5251-5283`). That keeps the first record's package (`:5256`, `candidates.remove(0)`) and appends every record's body. Every later record's package, with all parts and relationships its values added, is dropped. Because every record started from the same template clone, every record allocates the same next relationship id and the same next part name, so a later body either points at the first record's part or at a relationship the kept package does not hold. `remap_body_identities` (`:14211-14220`) and `BodyIdentityRemap` (`:14197-14209`) remap bookmark, content control, drawing and name identities, never relationship ids, and nothing copies parts.

Observed at a8380ff1 on the predecessor export (`DESIGN/logs/f316-base-run4.log`):

| Case | `mail_merge_rich` per record | `mail_merge_sections_rich` |
|---|---|---|
| Four image values red, green, blue, yellow | Each output shows its own colour through `rId1` and `/word/media/image1.png` | All four sections show red, one image part, one image relationship `rId1` |
| Record 1 text, records 2 and 3 images | Correct | Sections 2 and 3 reference `rId1`, which the package does not hold, and no media part exists. The saved package is corrupt |
| Three fragment values, each one picture | Correct | All three show red |
| Three fragments, each one chart with an embedded workbook, series `S-red`, `S-green`, `S-blue` (`probe_f316e.rs`, `DESIGN/logs/f316e-base-run3.log`) | Correct | Every section references `rId1`, `/word/charts/chart1.xml` with series `S-red` and its workbook. One chart part and one workbook exist |
| Three fragments, each one footnote `note-{colour}` | Correct | Every section references footnote 3, whose text is `note-red`. Only one footnote exists |
| Three fragments, each one comment | Correct | Every section references comment 0, `comment-red` |
| Fragments with a numbered, a bullet and a numbered list | Correct | Every section uses `numId` 1, numbered, so the bullet list renders numbered |
| Fragments each defining paragraph style `Fancy` as red, green, blue | Correct | Every section uses `Fancy`, red |
| Two fragments each binding a content control to a custom XML store with the same item id (`probe_f316d.rs`) | Correct | One store part, holding red. Both bindings name that store, so record 2's control is bound to record 1's data |
| Template relationships hold `rId4294967294`, two image records | Each returns | Returns. Both sections show red through `rId4294967295` |

The probe also found a predecessor refusal with the same cause (`DESIGN/logs/f316b-base-run1.log`). A template whose region row holds a bookmark (`TableStart:Items`, a paragraph with `w:bookmarkStart w:id="1" w:name="Item"`, `TableEnd:Items`) refuses `mail_merge_sections_rich` for two or more records with `Err(Other("duplicate bookmark id 1 in authored XML"))`, while `mail_merge_rich` returns every record. Templates whose bookmarks are only at top level merge correctly. Hypothesis, not isolated: the section path reserves the later records' bookmark ids into a local `identifiers` clone (`:5199-5209`) that is never installed in the kept package's document (`:5256`), and the final reopen sees the collision. The clone alone does not explain it, because the flat path uses the same detached clone (`:5126-5137`) and merges top-level bookmarks correctly (`DESIGN/logs/f316b-base-run1.log`, `mark-only`). The fixed route reserves into the published candidate's identifiers and does not depend on the cause.

No binding reaches either method. `grep -rln "mail_merge_rich\|mail_merge_sections_rich\|mail_merge_sections" crates/rdocx-py crates/rdocx-wasm crates/rdocx-cli` finds nothing. The defect is Native only.

## What a record can add, and how each kind must survive

"Route" names the code that adds the kind during `expand_rich_body` (`field.rs:5391-5473`). "Predecessor" is what the section output keeps. "Fixed" is the rule this plan makes true, and the A-ID that proves it.

| Kind | Route | Predecessor | Fixed | Proof |
|---|---|---|---|---|
| Image value: media part `/word/media/imageN.ext`, content type, main `image` relationship, `wp:docPr` id | `replace_rich_run` (`:8395-8483`), `stage_embedded_image` (`:8468`, `document.rs:43987-44000`), `add_image_relationship_checked` (`document.rs:32939-32948`), `reserve_part_name` (`document.rs:6520-6537`), `reserve_drawing_id` (`:8471`) | Lost for records 2 and later. Embeds alias record 1's part or dangle | One part, content type and relationship per image, distinct ids and names, every `r:embed` resolves to its own bytes, every `wp:docPr/@id` in the main part distinct | A1, A2, A5 |
| Fragment main-part internal relationships and their reachable part closure: pictures, charts and embedded workbooks, OLE and package parts, diagrams, headers or footers referenced from a section break inside the fragment, any other internal target | `import_fragment_content_with_state` (`:5741-6880`), `imports` (`:5935-5970`), `discover_fragment_part_closure`, `reserve_fragment_part_name` (`:6395-6400`, `document.rs:6682`), `add_internal_relationship_checked` (`:6455-6467`) | Lost for records 2 and later | Copied once per record under fresh part names (`image1-merge-1.png` when record 1 took `image1.png`) and fresh relationship ids. The rich policy `rename_all().with_style_reuse(true)` (`:5512`) keeps related-part and numbering reuse off (`document.rs:1429-1437`), so `equivalent_fragment_leaf_part` (`:6882`) is not consulted and even equal bytes get their own part per record. A renamed nested part's own relationships are rewritten to its renamed targets (`:6410-6430`). The rename branch's opaque payload refusals (`:6427`, `:6440`) now apply to records 2 and later (Error order) | A3 (a) pictures, A3 (b) charts with an embedded workbook, a two-level closure. A7 (e) and (f) for the refusals. OLE, diagrams and headers take the same `imports` and closure code and are not separately exercised |
| Fragment external relationships, including external hyperlinks | Refused, `allow_external_relationships` is `false` for rich merge (`:5506-5519`, refusals at `:5950`, `:6039`, `:6232`, `:6384`) | Refused, "rich mail merge fragment has a non-internal relationship" | Unchanged refusal | A8 (d) |
| Internal hyperlinks and REF fields to a bookmark | No relationship. They follow bookmark names through `remap_fragment_xml_identities` at import and `remap_body_identities` for later records | Correct for top-level bookmarks | Unchanged rule, same remap function | A6 |
| Footnotes and endnotes: note part when absent, its relationship, note entries, note-owned relationships and parts | `ensure_fragment_note_part_staged` (`:6109-6118`), id allocation from the destination part (`:6119-6178`), `publish_fragment_note_staged` (`:6858`, `document.rs:41545-41639`) | Lost for records 2 and later. Their references alias record 1's note ids | Each record's notes appended under fresh ids, references rewritten | A4 (a) |
| Comments: comments part and `commentsExtended`, their relationships, comment ids, paragraph ids, comment-owned relationships | `ensure_fragment_comment_models_staged` (`:6021`, `comments.rs:1173-1179`), `import_fragment_comments_staged` (`:6664`, `comments.rs:1201-1294`) | Lost for records 2 and later. References alias record 1's comment ids | Each record's comments imported under fresh ids from the shared identifier owner | A4 (b) |
| Styles: styles part when absent, added styles, collision renames | `remap_fragment_style_collisions` (`:5903`), `reserve_merge_bundles` and `merge_styles` (`document.rs:51357-51421`) | Lost for records 2 and later. A same-id style from record 1 wins | A later record's different definition is renamed (`FancyMerge1`), an equal definition is reused | A4 (d) |
| Numbering: numbering part when absent, abstract and instance definitions | `insert_document_fragment_content_staged` (`:6768`), `remap_merged_numbering` (`document.rs:51490`) | Lost for records 2 and later. Their `numId` aliases record 1's | Fresh instance and abstract ids per record | A4 (c) |
| Custom XML binding stores: item part, item properties part, main `customXml` relationship, store item id | `binding_stores` (`:5971-6000`), store id remap when the destination already holds the id (`:6317-6345`) | Lost for records 2 and later. Their bindings name record 1's store | A later record whose store id an earlier record already copied gets the remapped id `{F2760000-0000-4000-8000-000000000001}` and its own item and properties parts | A4 (e) |
| Identities without parts: bookmark ids and names, content control ids, `wp:docPr` ids, non-visual drawing ids, `w14:paraId` | Template copies, region remaps (`remap_rich_body_content`, `:7396-7418`), fragment remaps, section remap (`:5205-5209`) | Remapped for top-level identities. Region bookmarks refuse (Problem) | Same remap function for every record after the first, against one allocator state that has seen every earlier record. Record 1's typed drawings are renumbered at the combined reopen (Output parity) | A6. Drawing ids: A1 (d), A3, A5 |
| Revision and annotation marker ids inside fragments | `fragment_marker_id_edits` (`:7698-7794`) against the destination package parts | Freshened per record against that record's package | Freshened against the shared package. Not remapped across sections, as before | Inventory only, unchanged rule |
| Template-held parts: styles, numbering, settings, theme, fonts, headers, footers, template images and hyperlinks | Present in the template clone | Shared once | Shared once. Every section references the template's relationship | A5 |

`mail_merge_rich` keeps its per-record candidates. Its outputs are correct and are not changed.

## Spec reference

- `docs/hld/10-bindings-spec.md`, "Native Word facade stability", the rich merge paragraph at lines 2798 to 2813, in particular "`Document::mail_merge_sections_rich` combines those validated bodies through the same section assembly contract as flat merge." (`:2801-2802`) and "Invalid markers, value kinds, dimensions, XML text, fragments, relationships, or callback results fail atomically." (`:2807-2809`).
- `docs/hld/04-opc-and-packaging.md`, "Stored-package validation and damaged-input refusal", the mail merge paragraphs at lines 2127 to 2162, in particular "Combined output reuses the first validated package and replaces only its main body" (`:2139-2140`) and the rich merge paragraph (`:2150-2162`).
- `docs/hld/04-opc-and-packaging.md`, "Part naming", lines 1232 to 1263, the suffix rule for media and the Word relationship identifier paragraph.
- `docs/hld/14-development-backlog.md` at a8380ff1, F-X316, lines 9407 to 9417.

## Approach

### The product change

Only `crates/rdocx/src/field.rs` changes. `mail_merge_sections_rich` stops calling `mail_merge_rich` and expands every record into one staging candidate. The prototype diff is `DESIGN/logs/f316-proto.diff`.

```rust
/// Materialize rich merge records as next-page sections in one document.
#[allow(clippy::type_complexity)]
pub fn mail_merge_sections_rich(
    &self,
    data: &MailMergeData,
    mut formatter: Option<
        &mut dyn FnMut(&MailMergeFormatContext<'_>, &mut MailMergeFormattedText) -> Result<()>,
    >,
) -> Result<Document> {
    if data.records.is_empty() {
        return Err(Error::Other(
            "rich mail merge requires at least one record".to_owned(),
        ));
    }
    // Every record expands into one staging candidate, so each record's
    // images, fragment parts and relationships get their own names and ids.
    let mut candidate = self.clone_for_staging();
    let mut identity_state =
        BodyIdentityState::from_documents(std::slice::from_ref(&candidate))?;
    let template = std::mem::take(&mut candidate.document.body.content);
    let mut records = Vec::with_capacity(data.records.len());
    for (record_index, record) in data.records.iter().enumerate() {
        let record_number = one_based_record_number(record_index)?;
        let mut region_path = Vec::new();
        let scopes = vec![record];
        let mut output_sequence_number = 0;
        records.push(expand_rich_body(
            &mut candidate,
            &template,
            data,
            &scopes,
            "records",
            &mut region_path,
            record_number,
            &mut output_sequence_number,
            &mut identity_state,
            &mut formatter,
        )?);
    }
    for record in records.iter_mut().skip(1) {
        remap_rich_body_content(&mut candidate, record, &mut identity_state)?;
    }
    let sect_pr = candidate.document.body.sect_pr.clone();
    let bodies = records
        .into_iter()
        .map(|content| CT_Body {
            content: content.into_iter().map(Arc::new).collect(),
            sect_pr: sect_pr.clone(),
        })
        .collect();
    assemble_mail_merge_sections(candidate, bodies)
}
```

The expansion arguments are exactly those `mail_merge_rich` passes (`:5164-5181`): source name `"records"`, an empty region path, a one-based record number and a fresh output sequence number per record. The difference is that one candidate and one `BodyIdentityState` serve every record, so the relationship, part name, drawing, bookmark, comment, note, numbering and store allocators of record k see every part record 1 to k-1 added.

`combine_mail_merge_sections(mut candidates: Vec<Document>)` becomes `fn assemble_mail_merge_sections(mut combined: Document, bodies: Vec<CT_Body>) -> Result<Document>`. Its body is unchanged except that it no longer collects the bodies and removes the first candidate itself. The flat `mail_merge_sections` (`:5122-5140`) builds the same two arguments in place of its single call at `:5139`:

```rust
let bodies = candidates
    .iter()
    .map(|candidate| candidate.document.body.clone())
    .collect();
assemble_mail_merge_sections(candidates.remove(0), bodies)
```

So the flat path performs the same operations in the same order. One assembler serves both callers, and no type, trait, generic, module or file is added. `CT_Body` is already imported (`field.rs:18`).

### Identity remapping

Records after the first are remapped with `remap_rich_body_content` (`:7396-7418`), the function region rows already use (`:5434`). It is `remap_body_identities` with `drop_paragraph_identities` set, applied to a staging copy of the candidate whose body is that record's content. So every later record gets fresh bookmark ids and names, content control ids, `wp:docPr` ids and non-visual drawing ids, REF fields and `w:anchor` follow renamed bookmarks, and `w14:paraId` and `w14:textId` are dropped, exactly as `remap_body_identities` did on the separate candidates. The remap never touches the first record, which keeps the template's bookmark, content control and name identities. Its typed drawings are renumbered later, by the combined reopen, as Output parity explains. The remap runs after every record has expanded, as today (`:5198-5209` after `:5197`), and against the expansion's shared state, which holds the template's identities and every value allocated while expanding. Bookmark and drawing ids come from the candidate's `DocumentIdentifiers`, which is the document that is published, so no reservation is made into a detached clone.

### Error order

Order of the predecessor: the empty-records refusal (`:5151-5155`), then for each record its expansion followed by its own `prepare_and_reopen_staged` (`:5183`), then `BodyIdentityState::from_documents(&candidates)` (`:5198`), the later-record remaps (`:5204-5209`) and the combined reopen (`:5282`).

Order of the fixed path: the same empty-records refusal and message, then for each record its expansion, then the later-record remaps, then one combined reopen.

- Every refusal raised inside an expansion keeps its position: region markers and depth, value kinds, the formatter callback, invalid XML text, image dimensions, the F-X315 image relationship admission, drawing ids and every fragment refusal, record by record in document order. Observed equal on both trees: three records where record 2 holds `\u{1}` and record 3 a zero-width image return `Err(Other("rich mail merge field Name contains invalid XML character U+0001"))` with the formatter log `["Name#1", "Name#2"]` (`DESIGN/logs/f316-{base,proto}-run4.log`, `F316 order`).
- Allocations and collisions are now cumulative. The predecessor imported each record into a fresh template clone, so each allocator range was consumed once per record, and a fragment part, style or binding store took the importer's rename branch only when it collided with the template. In the shared candidate, every fragment part, style or store of record 2 and later that an earlier record also copied collides with that copy and takes the rename branch: `-merge-N` part names (`field.rs:6388-6401`), style renames (`remap_fragment_style_collisions`, `:7179-7300`) and store id remaps (`:6317-6345`). Every refusal on those branches therefore becomes reachable for a later record on a template that never reaches it. They form one class with exhaustion. The error is the existing admission or importer error, unchanged, raised at the allocation or rename that fails, record by record:
  - Relationship exhaustion: `relationship id range is exhausted` for an image value (as F-X315 and Q-S961-INT-20 fixed it) and `rich mail merge relationship allocation failed for /word/document.xml: relationship id range is exhausted` for a fragment. Observed, A7 (a) and (d).
  - Opaque payload renames: `document fragment part {source_part} embeds renamed target {target}; opaque payload cannot be rewritten safely` (`field.rs:6427`) and `document fragment part {source_part} embeds renamed part name {old}; opaque payload cannot be rewritten safely for {destination_part}` (`:6440`). Observed, A7 (e) and (f).
  - Range exhaustion on the rename branches, by source only: `rich mail merge part-name range is exhausted` (`document.rs:6700`), `rich mail merge fragment style name space is exhausted` (`field.rs:7237`), `document fragment custom XML store ID range is exhausted` (`:6334`), and the existing drawing, bookmark, comment, note and numbering id messages. The first three count a `u64` ordinal, the part-name loop (`document.rs:6681-6701`), the style-name loop (`field.rs:7229-7238`) and the store id search over `1_u64..` (`field.rs:6326`), so they are unreachable in practice. They are inventory of the class, not a testable promise, and no A-ID asserts them.
  - Not newly reachable: the store ambiguity refusal (`:6342`) needs two destination stores with one item id. A remapped store receives a fresh id, so neither path creates that state from records, and it stays reachable only from the template, as before.

  This is the intended change. In every one of these cases the predecessor returned a wrong document: both sections of A7 (e) and (f) alias record 1's `rId1` (`DESIGN/logs/f316e-base-run3.log`, `F316E embeds`).
- A reopen failure of one record's content now surfaces at the combined reopen, after later records have expanded and their formatter calls have run. Decided under Q-S961-INT-28, option A: "INT 2026-11-12 under the user direction to handle F-X316: accept option A. The same checks run on the same content, no known input reaches it, and the predecessor returned a wrong document in that case anyway." No input found by source or probe makes a record's reopen fail after its expansion succeeds.

### Atomicity

`mail_merge_sections_rich` takes `&self`. The candidate is `self.clone_for_staging()`, image staging commits only onto that candidate, and on `Err` the candidate and the partial records drop when `?` returns. Every probe leg asserts the template's saved bytes are unchanged on success and on error (`sections` in `probe_f316.rs`). The formatter is still the only caller-visible side effect.

### Output parity

A one-record merge and a text-only multi-record merge produce byte-identical packages on the predecessor and the prototype: the single image record of F-X315 A4 (b) and three text records over a template with a top-level bookmark, a REF field, an internal hyperlink, a content control and a plain region (`DESIGN/logs/f316-single-image-{base,proto}.txt`, `f316-text-identities-{base,proto}.txt`, every part digest and the whole-package digest equal). In a two-image merge the only `word/document.xml` differences are the second `r:embed` (`rId1` becomes `rId2`) and the two `wp:docPr` ids (1 and 2 become 4 and 3, still distinct), and the package gains `rId2` and `/word/media/image2.png` (`DESIGN/logs/f316-two-images-diff.txt`).

Record 1's drawing moves from 1 to 4 at the combined reopen's drawing canonicalization, not in the identity remap. `prepare_staged_package_in` (`document.rs:30605`) calls `canonicalize_drawing_ids` (`:30675`, `:30677`), which takes `canonicalize_all_drawing_ids` (`:28133`) when the main part changed. That function renumbers every typed authored drawing, an inline or anchor whose `raw_xml` is `None` (`authored_drawing`, `:26904`, collected at `:28445`). Its occupied set is the template's preserved drawing ids plus every live `wp:docPr` id in the main part, minus the authored slots' own ids, plus the live ids of non-authored related story parts (`:28582-28596`). Each authored slot then takes `reserve_u32` (`:28601`), which returns the largest occupied id plus one (`:7047-7062`).

- Record 1's image drawing is still the typed inline that `replace_rich_run` built, with id 1, so it is an authored slot.
- Record 2's drawing went through `remap_body_identities`, which reparses the body (`field.rs:14211-14220`), so it is preserved XML with its remapped id 3 and counts as occupied.
- Record 1 therefore takes 4. The predecessor reopened record 1 alone, so its drawing became 1 at that reopen and was parsed XML by the combined reopen.

The new id exceeds every preserved template id and every live id in the main part and its related stories, so it cannot collide with a template-held drawing or with a later record's. A one-record merge has no other live id, so its drawing still takes 1, which is why A8 (c) is byte-identical. Observed fixed sequences in document order, all distinct (`DESIGN/logs/f316e-proto-run3.log`): three images `6, 4, 5`, the A5 template with two records `6, 1, 4, 5` (merged, held, merged, held), three fragment pictures `1, 4, 5` and three chart fragments `1, 4, 5`. The predecessor gives `1, 2, 3`, `2, 1, 3, 4`, `1, 2, 3` and `1, 2, 3` (`DESIGN/logs/f316e-base-run3.log`). A1 (d), A3 and A5 assert distinctness, not the exact ids.

### Cost

Diagnostic only, debug build, one sample each, not an acceptance budget (`DESIGN/logs/f316c-{base,proto}-run1.log`). Sections with 200 image records took 9422 ms on the predecessor and 2461 ms on the prototype, and 200 fragment records 11906 ms and 7336 ms, because the predecessor serialized and reopened every record and the prototype reopens once. Package parts are `Arc<Vec<u8>>` (`crates/oxml-opc/src/package.rs:253`), so the per-image staging clone copies part handles, not bytes. The story has no performance criterion.

### Semver

`rdocx` (published 0.17.0) gains no public item and changes no signature. `mut` on the `formatter` binding is not part of the signature. `mail_merge_sections_rich` changes output for templates whose records add parts, returns `Ok` for region bookmark templates it refused, and returns the existing admission or importer error where a later record exhausts a range or takes a rename branch that refuses (Error order). Every such input previously returned a wrong document. That is a patch-level fix. `mail_merge_rich`, `mail_merge` and `mail_merge_sections` change no output. Python, WASM and CLI do not expose these methods.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Each record's parts and relationships survive with distinct ids and names | `Document::mail_merge_sections_rich`. Image values in body, table cell and content control placements reach the same `replace_rich_run` (`:8395`). Fragment values reach `import_rich_fragment` (`:5502-5520`) | One staging candidate, the existing allocators | Return value, saved and reopened package, per-section resolution of `r:embed`, footnote, comment, `numId`, `pStyle` and store references |
| Template-held parts are shared | Same | The template clone | Saved package, relationship identity across sections |
| Later records get fresh identities, the first keeps the template's | Same | `remap_rich_body_content` against the shared `BodyIdentityState` | Reopened bookmarks, saved `w:sdtPr/w:id`, REF instructions and anchors |
| Allocation exhaustion and rename branch refusals on a later record | Same | Existing admission and importer errors | Exact error, template bytes |
| Error order, formatter calls and atomicity | Same | Unchanged expansion code | Exact error, formatter log, template bytes |
| Flat section assembly unchanged | `Document::mail_merge_sections` | `assemble_mail_merge_sections` with the first candidate and every body | Existing flat section tests |
| Per-record merge unchanged | `Document::mail_merge_rich` | Untouched | Per-record outputs as controls, existing rich merge tests |
| Excluded | Python, WASM, CLI | No route | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `mail_merge_sections_rich(&self, data: &MailMergeData, formatter: Option<&mut dyn FnMut(&MailMergeFormatContext<'_>, &mut MailMergeFormattedText) -> Result<()>>) -> Result<Document>`, image values | Record k's picture shows record k's bytes through its own relationship and media part. Records with text in place of a picture add nothing and later embeds still resolve. Signature unchanged | `field.rs:5188-5212`, `:8462-8473` | A1, A2 |
| Same, fragment values | Each record's pictures, charts and their workbooks, notes, comments, numbering, styles and binding stores resolve to its own content | `field.rs:5741-6880`, nested closure `:6388-6440` | A3, A4 |
| Template-held parts | Shared relationship id and part across sections | Template clone | A5 |
| Identities | First record keeps `Mark`, `w:id` 0 and control id 7. Later records get `MailMerge1`, `MailMerge2` and control ids 1 and 2, with REF and anchor following. Region bookmarks across records return distinct names instead of refusing, `MailMerge1, 2, 7, 8, 9, 10` for three records. Every `wp:docPr/@id` distinct | `field.rs:7396-7418`, `:14092-14177`, `:14211-14268`, `document.rs:28133`, `:28582-28601` | A6, A1 (d), A3, A5 |
| Later-record exhaustion and rename refusals | Template relationships hold `rId4294967294`: two image records `Err(Other("relationship id range is exhausted"))`, image then fragment picture `Err(Other("rich mail merge relationship allocation failed for /word/document.xml: relationship id range is exhausted"))`, image then text returns. Two records of one fragment whose payload embeds a part name or target that record 2 must rename return the importer's opaque payload refusal. Template bytes unchanged | `document.rs:6392-6414`, `:7064-7073`, `field.rs:6455-6467`, `:6427`, `:6440` | A7 |
| Order and empty input | As Error order. Empty records `Err(Other("rich mail merge requires at least one record"))` | `field.rs:5197`, `:5151-5155` | A8 |
| Parity | One-record and text-only merges byte-identical to the predecessor | Probe digests | A8 (c), A6 (a) |

## Dependency readiness

The backlog declares `**Depends on**: F-X315` (`docs/hld/14-development-backlog.md:9411`). F-X315's product commit 3f8300fc ("return relationship exhaustion from rich mail merge images") is an ancestor of a8380ff1, so `field.rs:8468` already calls `stage_embedded_image` and `rich_mail_merge_returns_relationship_exhaustion_instead_of_panicking` is at `crates/rdocx/src/document.rs:79267-79525`. F-X315 is integrated at 3f8300fc and reviewed, but not `done`: at ce801eb3 `docs/sprints/BACKLOG.md:897` and `docs/sprints/CURRENT_SPRINT.md:55` still read `in-progress`, its completion metadata pending. F-X317, approved at ce801eb3, shares no file or route with F-X316. F-X316 relies on F-X315 only for the non-panicking image admission and its unprefixed error (Q-S961-INT-20). F-X316 cannot be claimed until F-X315 is `done` or an approved dependency-prefix checkpoint names it. Approval of this plan does not mark F-X315 done.

Re-pin at the F-X316 claim Base:

- `field.rs:5122-5140`, `:5144-5212`, `:5251-5283`, `:7396-7418` and `:8462-8473` read as cited, and `mail_merge_sections_rich` still begins with `self.mail_merge_rich(data, formatter)?`.
- The F-X315 test still expects `A1d` and `A4b` through `mail_merge_sections_rich`. Both stay green on the prototype (`DESIGN/logs/f316-proto-existing-lib.log`).
- F-X314 is `in-progress` on `work/f-x314-claude` (claimed at 7f5f04e0) and not integrated. Its plan edits `crates/rdocx/src/field.rs` (`.claude/plans/F-X314-design.md:158`, `:350-354`). F-X316 edits none of those sites, but three of them lie on routes F-X316's acceptance runs:
  - `word_value_edits` (HEAD `field.rs:7465`) and the style rename splice (HEAD `field.rs:7505`, `replacement: new.as_bytes().to_vec()`, historically the F-X314 pin `:7173`), which A4 (d)'s `FancyMerge1` and `FancyMerge2` renames go through. Under F-X316 every later record whose fragment style collides with an earlier record's takes this branch, so by F-X314's own plan row a style id holding `&` reaches the splice on record 2, not only on a template collision.
  - `word_value_attributes` (HEAD `field.rs:7017`), which also reads `w:numId` for the fragment numbering closure (F-X314 plan `:158`), exercised by A4 (c).
  - `add_attribute_value_edit` (HEAD `field.rs:15123-15149`, F-X314 pin `:14797-14803`), which `collect_body_reference_edits` (`:15044`) calls for every REF `w:instr` rewrite (`:15075`). That is A6 (a)'s REF leg on the `remap_rich_body_content` route.

  Whichever of the two integrates second rechecks these pins on the integrated base, reruns A4 (c), A4 (d) and A6 (a), re-records the A6 (a) and A8 (c) digests there, and reruns M1 to M6. The digests are expected to equal those recorded before that integration, because neither input holds a tab, line feed or carriage return or a style or bookmark name that F-X314 decodes differently. A difference stops the integration for review. Neither story moves the hash baseline.

## Acceptance criteria

Fixture helpers already in `crates/rdocx/tests/integration_test.rs`: `fx265_png` (`:30365`), `fx265_shown_colours` (`:30404`), `fx265_style` (`:30761`), `fx265_restyle` (`:30767`), `document_with_body_inner` (`:27673`). Colours are `fx265_png([200, 0, 0])` red, `[0, 200, 0]` green, `[0, 0, 200]` blue and `[200, 200, 0]` yellow. A field is `<w:p><w:fldSimple w:instr=" MERGEFIELD {name} "><w:r><w:t>{name}</w:t></w:r></w:fldSimple></w:p>`. An image value is `MailMergeImage { data, filename: format!("{colour}.png"), width: Length::inches(1.0), height: Length::inches(1.0) }`. The exhausted template is built inside the test as F-X315's `template_bytes` does (`document.rs:79282-79308`), with the External hyperlink `rId4294967294` pushed onto `/word/document.xml`'s relationships, saved with `write_to` and opened with `Document::from_bytes`. A section split is the saved `word/document.xml` cut after each `</w:sectPr>` or `<w:sectPr/>`. Each merge leg is reduced to one string, `returned` plus its observations or `error {error:?}`, and each leg asserts the template's `clone_for_staging().to_bytes()` is unchanged. Before calling `fx265_shown_colours`, which unwraps the relationship lookup (`:30395`), each picture leg checks that every `r:embed` id in the saved main part resolves and records `dangling {id}` otherwise, so a predecessor leg reports instead of panicking. A drawing id check collects every `id` of `<wp:docPr` in the saved main part and records `docPr {count} distinct {bool}`. A chart fragment is a `Document::new()` after `add_chart(ChartKind::Bar, Length::inches(3.0), Length::inches(2.0), &ChartData { categories: vec!["North".to_owned()], series: vec![(format!("S-{colour}"), vec![k])], ..ChartData::default() })` with k 1.0, 2.0 and 3.0, as `staged_ids_keep_targets` (`:30509-30525`) authors one, taken as `to_bytes`. A payload fragment is edited through `OpcPackage::from_reader`, `set_part` and `write_to`, as the exhausted template is. One `assert_eq!` compares the vector of `(leg, outcome)` pairs, so the predecessor failure shows every leg.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A0 | Template `Name` and `Picture` fields. Three records red, green, blue image values through `mail_merge_rich` | Output k shows only colour k | Fixture control | `rich_section_merge_keeps_each_record_part_and_identity` in `crates/rdocx/tests/integration_test.rs`, GREEN on predecessor and fixed | none |
| A1 | Same template and records through `mail_merge_sections_rich`, saved and reopened | (a) `fx265_shown_colours(.., 0, ..)` is `["red", "green", "blue"]`. (b) The main relationships hold three distinct `image` relationships to three distinct media parts. (c) The saved main part holds exactly two `w:type w:val="nextPage"`. (d) `docPr 3 distinct true` | Native sections | Same test. Predecessor RED in (a) and (b): `["red", "red", "red"]`, one relationship. GREEN fixed. (c) and (d) GREEN on both. (d) guards the reopen renumbering of Output parity, observed fixed `6, 4, 5` and predecessor `1, 2, 3` on a template holding only the `Picture` field (`DESIGN/logs/f316e-{proto,base}-run3.log`, `three-images`) | none |
| A2 | Record 1 `Name: Text("text")`, `Picture: Text("no picture")`. Records 2 and 3 green and blue images | Every `r:embed` resolves, shown `["green", "blue"]` in sections 2 and 3 | Native sections | Same test. Predecessor RED: `dangling rId1` twice, no media part | none |
| A3 | (a) Template `Picture` field. Three records whose `Picture` is `Fragment` of a `Document::new()` with one `add_picture` of red, green, blue. (b) Template `Body` field. Three records whose `Body` is the chart fragment for red, green, blue, and the same records through `mail_merge_rich` | (a) Shown `["red", "green", "blue"]`, three distinct media parts, `docPr 3 distinct true`. (b) Per section, the `r:id` of `c:chart` resolves to a chart part whose XML holds `S-{colour}`, and that part's `package` relationship resolves to a workbook whose bytes equal record k's fragment workbook. Main relationships `rId1`, `rId2`, `rId3`, chart parts `/word/charts/chart1.xml`, `chart1-merge-1.xml`, `chart1-merge-2.xml` with workbooks `/word/embeddings/Workbook1.xlsx`, `Workbook1-merge-1.xlsx`, `Workbook1-merge-2.xlsx`. `docPr 3 distinct true`. `mail_merge_rich` returns three documents | Native sections, fragment route, nested closure (`field.rs:6410-6430`) | Same test. Predecessor RED: (a) `["red", "red", "red"]`. (b) every section `rId1` to `chart1.xml`, series `S-red`, workbook red, one chart part and one workbook. GREEN fixed. The (b) rich leg GREEN on both. Observed in `DESIGN/logs/f316e-{base,proto}-run3.log`, `F316E charts`. Drawing ids observed fixed `1, 4, 5` and predecessor `1, 2, 3` in (a) and in (b) | none |
| A4 | Template `Body` field. Three records whose `Body` fragment holds (a) a footnote `note-{colour}` referenced from its paragraph, (b) a comment `comment-{colour}` over its paragraph's run, (c) a numbered, a bullet and a numbered list item, (d) a paragraph with style `Fancy`, added with `fx265_restyle(.., None, &fx265_style("Fancy", "Fancy", colour))` for `FF0000`, `00FF00`, `0000FF`, (e) two records whose fragment binds a content control to a store added with `add_custom_xml_store`, holding `red` and `green`, whose item ids are equal | Per section, the referenced footnote text contains `note-{colour}`, the referenced comment text is `comment-{colour}`, `numbering_is_bullet` gives `false, true, false`, the referenced style's `w:color` is the record's colour, and each binding's store item part holds its own record's value | Native sections, fragment route | Same test. Predecessor RED: every section resolves to record 1. GREEN fixed: footnote ids 3, 4, 5, comment ids 0, 1, 2, `numId` 1, 2, 3, styles `Fancy`, `FancyMerge1`, `FancyMerge2`, stores `{00000000-0000-4000-8000-000000000000}` and `{F2760000-0000-4000-8000-000000000001}` (`DESIGN/logs/f316-proto-run4.log`, `f316d-proto-run1.log`) | none |
| A5 | Template from `Document::new()` with `add_picture` yellow, saved, with the `Picture` field paragraph inserted directly after `<w:body>` (as `DESIGN/probes/probe_f316.rs:223-226` does through `template_from`), so in document order each section holds its merged picture before the held picture. Two records red and green images | `fx265_shown_colours(.., 0, ..)` is `["red", "yellow", "green", "yellow"]`. Both yellow embeds use the same relationship id and the package holds exactly one part with yellow bytes. `docPr 4 distinct true` | Native sections | Same test. Predecessor `["red", "yellow", "red", "yellow"]`: yellow shared (GREEN), merged pictures RED. Drawing ids GREEN on both, observed fixed `6, 1, 4, 5` and predecessor `2, 1, 3, 4` (`DESIGN/logs/f316e-{proto,base}-run3.log`, `held-two`) | none |
| A6 | (a) Template with `<w:bookmarkStart w:id="0" w:name="Mark"/>` around the `Name` field, `REF Mark \h`, `<w:hyperlink w:anchor="Mark">`, a block content control with `w:id` 7, and a plain `Items` region with an `Item` field. Three text records with two region rows each. (b) Template whose `Items` region row holds `<w:bookmarkStart w:id="1" w:name="Item"/>`, two and three records | (a) Reopened bookmarks `Mark`, `MailMerge1`, `MailMerge2`, control ids `7`, `1`, `2`, REF instructions and anchors name `Mark`, `MailMerge1`, `MailMerge2`. The saved package bytes equal the predecessor's, digests recorded in the progress file. (b) Returns, every bookmark name and id distinct. Two records: names `MailMerge1`, `MailMerge2`, `MailMerge5`, `MailMerge6`, ids 0 to 3. Three records: names `MailMerge1`, `MailMerge2`, `MailMerge7`, `MailMerge8`, `MailMerge9`, `MailMerge10`, ids 0 to 5 (`DESIGN/logs/f316b-proto-run1.log`, `region-bookmark-only`). By source, consistent with both runs: record 1's rows take 1 and 2 in expansion, records 2 and 3 take 3 to 6 in expansion, and the remap after the loop gives them 7 to 10. The three-record names reject M6, which remaps inside the loop and gives `MailMerge1`, `MailMerge2`, `MailMerge5`, `MailMerge6`, `MailMerge9`, `MailMerge10` with the same ids (`DESIGN/logs/f316b-m6inloop-run1.log`). Two records do not discriminate M6 | Native sections | Same test. (a) GREEN on both, byte parity. (b) Predecessor RED for two and three records: `error Other("duplicate bookmark id 1 in authored XML")`. GREEN fixed | none |
| A7 | Exhausted template (`rId4294967294`) with `Name` and `Picture`. (a) two image records through sections. (b) the same through `mail_merge_rich`. (c) image then text through sections. (d) image then a fragment picture through sections. Template not exhausted, each payload fragment merged as one record and as two records through sections, and as two records through `mail_merge_rich`: (e) template `Picture` field, a `Document::new()` with `add_picture` red whose `/word/media/image1.png` bytes are followed by the bytes of `/word/media/image1.png`. (f) template `Body` field, a chart fragment whose `/word/charts/chart1.xml` holds `<!-- /word/embeddings/Workbook1.xlsx -->`, its workbook relationship target, directly after the part's XML declaration when it has one and otherwise at its first byte. The authored chart part has no declaration, so the comment is its first content, as `probe_f316e.rs` places it | (a) `error Other("relationship id range is exhausted")`. (b) `returned` two documents. (c) `returned`, one picture through `rId4294967295`. (d) `error Other("rich mail merge relationship allocation failed for /word/document.xml: relationship id range is exhausted")`. (e) one record `returned`, two records `error Other("document fragment part /word/media/image1.png embeds renamed part name /word/media/image1.png; opaque payload cannot be rewritten safely for /word/media/image1-merge-1.png")`, rich `returned` two documents. (f) one record `returned`, two records `error Other("document fragment part /word/charts/chart1.xml embeds renamed target /word/embeddings/Workbook1.xlsx; opaque payload cannot be rewritten safely")`, rich `returned` two documents. Template bytes unchanged in every leg | Native sections and rich | Same test. Predecessor RED in (a), (d) and the two-record legs of (e) and (f): `returned`, (a) and (d) both sections red through `rId4294967295`, (e) and (f) both sections through `rId1`. (b), (c), the one-record legs and the rich legs GREEN on both. (e) and (f) observed in `DESIGN/logs/f316e-{base,proto}-run3.log`, `F316E embeds`. A leaf picture whose bytes hold only its relative target `media/image1.png` returns on both, because `:6427` checks only the relationships of the part being copied (`picture-target`) | none |
| A8 | (a) Three records, record 2 `Name: Text("\u{1}")`, record 3 a zero-width image, with a formatter logging `"{field_name}#{record_number}"`. (b) Empty records. (c) The single image record over the F-X315 `Logo` template. (d) Through the `Body` field template of A3 (b), one record whose `Body` is a fragment whose main relationships hold an External hyperlink | (a) `error Other("rich mail merge field Name contains invalid XML character U+0001")`, log `["Name#1", "Name#2"]`. (b) `error Other("rich mail merge requires at least one record")`. (c) `returned`, saved part digests equal to the predecessor's, recorded in the progress file. (d) `error Other("rich mail merge fragment has a non-internal relationship")` | Native sections | Same test, GREEN on both. (a) to (c) were observed in the probes. (d) is by source (`field.rs:5950`), the fragment being a `Document::new()` after `append_hyperlink("link", "https://example.com/")`, and its first predecessor run records the observation | none |
| A9 | Existing controls, Test plan | Unchanged on predecessor and fixed | All | Named in Test plan | Final gate |

Semantic predecessor RED: A1 (a) and (b), A2, A3 (a) and (b), A4 (a) to (e), A5 merged pictures, A6 (b), A7 (a), (d) and the two-record legs of (e) and (f). A0, A1 (c) and (d), the drawing id legs of A3 and A5, the A3 (b) rich leg, A5 template-held, A6 (a), A7 (b), (c), the one-record and rich legs of (e) and (f), A8 and A9 are controls, GREEN on both. The test uses only public API present at a8380ff1, so it compiles on the predecessor. If a control differs from its stated value on the predecessor, stop and revise this plan.

Backlog promises: every record's images, fragment parts and relationships survive (A1 to A4), distinct relationship ids and media names (A1, A3), distinct drawing ids (A1 (d), A3, A5), template-held parts shared (A5), identity remapping for bookmarks and controls kept (A6), existing carriers including the F-X265 helpers (Acceptance fixture), predecessor RED and fixed GREEN (Test plan), independent review and its own labelled commit (checklist), harness unchanged (Hash harness), no new public API, file or module (Approach, Semver). The brief adds the inventory of every part kind (the inventory table), the error order and atomicity (A7, A8), the three-colour, text-first and fragment cases (A1, A2, A3), a nested fragment closure (A3 (b)) and exhaustion and rename refusals on a later record (A7).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | One, two, three and four records, image values, text-first, template-held picture | Each section shows its own bytes, held part shared, drawing ids distinct | Per-record candidates (predecessor), assembling from the template package (M4), dropping a section boundary (M5), a drawing id step that reuses a template-held or later-record id |
| C2 | Fragment pictures, charts with embedded workbooks, notes, comments, lists, styles, binding stores | Each section resolves to its own record, a nested part to its own renamed child | A fix that copies media but not companions, copies parts without the shared allocators, or renames a nested part without rewriting its own relationships |
| C3 | Top-level bookmarks, REF, anchor, control, plain region, region bookmarks | First record keeps template identities, later records fresh, region bookmarks distinct | No remap (M1), remapping the first record (M2), a remap state that has not seen earlier records (M3) |
| C4 | Exhausted relationship range met by the second record's image and fragment, and by a text second record. A free range where the second record's fragment payload embeds a part name or target that must be renamed, with one and two records | Admission and importer errors for the later record, success for text and for one record, `mail_merge_rich` unaffected | A fix that swallows the error and skips the picture, a capacity pre-check that refuses text-only merges, or a fix that reuses record 1's part to avoid the rename |
| C5 | Invalid text and zero-width image in later records, empty input, external fragment edge, three records of region bookmarks | Unchanged errors, formatter log and template bytes. Later-record names allocated after every expansion | Moving the remap into the expansion loop (M6), rejected by A6 (b)'s three-record names. Its other effect, a remap error raised before a later record's expansion error, has no known input and is not separately tested |
| C6 | One-record and text-only merges | Byte-identical to the predecessor | An implementation that reorders or renumbers unaffected output |

Omitted axes: content control and nested row placements of image values reach the same `replace_rich_run` with no branch on placement, as F-X315 recorded. Named `MailMergeData.sources` regions (`field.rs:2721`) are a placement axis that expands through the same `expand_rich_body` route and the same shared candidate, so they add no section-mode branch. OLE, diagrams and fragment-held headers share the `imports` and closure code that A3 (a) and (b) exercise, (b) at two levels. Headers and footers of the template are not merged by rich merge. Python, WASM and CLI expose no merge.

## Rejected alternatives

- Keep per-record candidates and teach the combiner to copy every later record's parts, renaming parts and rewriting relationship ids, note, comment, numbering, style and store ids. It duplicates the fragment importer's allocation and rewrite logic in a second place.
- Prepare and reopen a per-record copy after each expansion to keep the predecessor's per-record reopen position. It costs one extra serialization per record for an error position no known input reaches. Declined under Q-S961-INT-28.
- Remap each later record right after its expansion (M6). The predecessor remapped only after every record had expanded, and this plan keeps that step order. M6 interleaves the two, so a remap failure would precede a later record's expansion error (C5), and three region bookmark records receive other names than A6 (b) pins.
- Route `mail_merge_rich` through the shared candidate too. Its per-record outputs are correct, and sharing would make each output carry every other record's parts.
- Place the exhaustion leg in the F-X315 test in `document.rs`. Public API builds the near-exhausted template, and keeping every F-X316 leg in one integration test leaves the in-progress F-X315 carrier untouched.
- A new helper that wraps `expand_rich_body` for one record. Its body would be the argument setup the loop already holds.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `rich_section_merge_keeps_each_record_part_and_identity` in `crates/rdocx/tests/integration_test.rs`, directly after `template_merge_and_typed_insert_follow_the_same_rule` (`:30981-31096`) and before `fn form_tag` (`:31098`), using `fx265_png`, `fx265_shown_colours`, `fx265_style`, `fx265_restyle` and `document_with_body_inner`. One `assert_eq!` over the leg vector | A0 to A8 |
| local scoped | regression | Predecessor: export the claim Base with only the new test added, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test integration_test rich_section_merge_keeps_each_record -- --nocapture` | RED at the single equality with the legs named in Semantic predecessor RED. Record the A6 (a) and A8 (c) digests |
| local scoped | regression | Fixed source, same command in a new target | GREEN, A6 (a) and A8 (c) digests equal the predecessor's |
| local scoped | regression | Mutants, each its own export of the fixed source and its own target, on the new test. M1 delete the `remap_rich_body_content` loop. M2 `.skip(0)` in place of `.skip(1)`. M3 pass a fresh `BodyIdentityState::from_documents(std::slice::from_ref(&candidate))` built after the loop, whose body is empty, to the remap. M4 `assemble_mail_merge_sections(self.clone_for_staging(), bodies)`. M5 in `assemble_mail_merge_sections`, skip the section paragraph for non-final bodies. M6 delete the loop after expansion and remap each record with `record_index > 0` right after its own expansion (`DESIGN/logs/f316-m6-inloop.diff`) | M1 RED in at least A6 (a) and (b). M2 RED in at least A6 (a), the first bookmark renamed. M3 RED in at least A6 (b), a later record reusing a name an earlier region row took. M4 RED in at least A1 to A5. M5 RED in at least A1 (c), the `nextPage` count. M6 RED in at least A6 (b), three records, names `MailMerge5`, `MailMerge6` in place of `MailMerge7`, `MailMerge8`, as observed on the design export. A mutant RED in more legs than listed is not a deviation. Each result and its sha256 recorded |
| local scoped | regression | Existing controls on predecessor and fixed: `cargo test -p rdocx --test regression_test -- mail_merge rich_merge` (14 tests, including `sectioned_mail_merge_remaps_record_local_body_identities`, `flat_mail_merge_output_remains_unchanged_after_rich_merge_is_added`, `rich_merge_imports_images_and_fragments_without_relationship_or_identity_collisions` and `invalid_rich_merge_input_leaves_the_template_and_outputs_uncommitted`), `cargo test -p rdocx --test integration_test -- template_merge_and_typed_insert rich_merge mail_merge` (4 tests), `cargo test -p rdocx --lib -- rich_mail_merge mail_merge` (2 tests, including F-X315's) | Unchanged. All 20 passed on the prototype (`DESIGN/logs/f316-proto-existing-{regression,integration,lib}.log`) |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo check -p rdocx --all-targets`, `cargo clippy -p rdocx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | `/verify --full`, including step 10, Packaging, workspace tests with `--exclude rdocx-py --exclude rpptx-py`, the hash harness | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/10-bindings-spec.md`, the rich merge paragraph: replace "`Document::mail_merge_sections_rich` combines those validated bodies through the same section assembly contract as flat merge." (`:2801-2802`) with "`Document::mail_merge_sections_rich` expands every record into one staged document, so each record's images and fragment parts receive distinct relationship ids and part names, and then applies the section assembly contract of flat merge."
- `docs/hld/10-bindings-spec.md`, the same paragraph, after "after its dimension check and before its drawing id and any later field." (`:2809-2811`): "In section mode the range is shared across records, so an image or fragment of a later record can exhaust it on a template that is not itself exhausted. A fragment then fails with `rich mail merge relationship allocation failed for {owner}: relationship id range is exhausted`, where `{owner}` is the destination part that owns the relationship, the main document part for a main-body relationship. A later record's fragment whose opaque payload embeds a part name or target that must be renamed fails with the importer's existing refusal."
- `docs/hld/04-opc-and-packaging.md`, the rich merge paragraph (`:2150-2162`), after "receives fresh document identities before insertion.": "Section mode expands every top-level record into one staged candidate rather than one package per record. Each record's images, fragment parts, notes, comments, styles, numbering and binding stores therefore receive distinct relationship ids, part names and identities from allocators that have seen every earlier record, while template-held parts stay shared. Records after the first receive the fresh bookmark, control and drawing identities that flat section mode assigns, and the combined result is serialized and reopened once. A later record whose fragment part, style or binding store collides with an earlier record's takes the importer's rename path, so that path's existing refusals apply to it."
- `docs/hld/14-development-backlog.md`: none.

## Risk routing

- **Shared semantic behavior with multiple consumers** (`.claude/skills/differential-testing.md`, Composition and discriminating fixtures): one template and record set compared across `mail_merge_rich` and `mail_merge_sections_rich`, image and fragment values, every part kind and the identity remap, at return, save and reopen (A0 to A8).
- **Grammar, scope, compatibility mode or empty collection**: zero, one and many records, text-first, template-held and record-held parts, top-level and region identities, exhausted and free ranges, later-record rename collisions, with atomicity controls (C1 to C6).
- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`, `CLAUDE.md` structural rules): no item added and no signature changed. Behaviour changes as Semver records. Final gate `/verify --full` step 10, Packaging, already in the sprint union.
- Not triggered: no parser or serializer, unit, layout, crate edge, trait, generic, module, file, flag or binding. The section boundary paragraph is created by the unchanged assembler.

## Hash harness

Unchanged. `scripts/hash_harness.py` runs `crates/rdocx/examples/generate_all_samples.rs` (`scripts/hash_harness.py:319-330`) and hashes `word/document.xml`, `word/styles.xml`, `word/numbering.xml`, the PNG and three PDF entries (`:42-48`). `grep -rn mail_merge crates/rdocx/examples` finds nothing, so no sample reaches either merge method. Byte evidence for the changed route is A6 (a) and A8 (c), equal to the predecessor, and the A1 to A7 observations.

## Implementation checklist

- [x] Confirm F-X315 is `done` or covered by an approved dependency-prefix checkpoint, and complete every re-pin in Dependency readiness
- [x] Predecessor RED: the new test alone on an export of the claim Base, own target, failure diff recorded with the RED legs and the A6 (a) and A8 (c) digests. Stop and revise if a control differs
- [x] Product: `mail_merge_sections_rich`, `assemble_mail_merge_sections` and the flat caller in `crates/rdocx/src/field.rs`, as Approach shows
- [x] GREEN on the fixed source with equal digests, then M1 to M6, each in its own export and target
- [x] Existing controls, exits and counts from the runs
- [x] HLD 10 replacement and exhaustion sentences, HLD 04 sentences
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X316, keep each record's parts in rich section mail merge`, with `Tests,` and `Harness, unchanged` trailer lines

Checklist note, 2026-11-13, claude INT at batch integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f316-impl-1`. Mutants ran in place against a saved fixed file in one target under the user's disk rule, each with its mutated sha and a verified restore, and M7 to M13 were added for the note, comment and reply closure. The behaviour commit landed with the subject `F-X316, keep each record's images and fragment parts in rich section mail merge`. The header and footer route raised by microscope pass 4 is F-X318.

## Contract closure

Every promised operation has an entry point and an A-ID: image values (A1, A2), fragment parts of every probed kind including a two-level chart closure (A3, A4), template-held parts (A5), identities including distinct drawing ids (A6, A1 (d), A3, A5), later-record exhaustion and rename refusals (A7), order, empty input, parity and the external refusal (A8), existing behaviour (A9). The only public operation is the existing `mail_merge_sections_rich`. No binding exposes it, so no binding disposition is needed. The signature, error values and order are defined once, in Approach. Q-S961-INT-28 is decided, so no open question remains. Every refusal newly reachable for a later record is named in Error order, observed or marked by source. No cached projection, XML placement change or performance budget is involved. The inventory names every part kind and its proof. Kinds not separately exercised are named with the shared route that covers them. Mutants M1 to M6 each name the A-ID that rejects them. The plan stays a draft until an independent contract pass finds it closed and the INT approves it. Approval does not mark F-X315 done, and the claim waits for it as Dependency readiness states.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-28 (drafted as Q-F316-1) | F-X316 Approach, Error order, A8 | The predecessor reopened each record before expanding the next, so a reopen failure of record k stopped before record k+1's formatter calls and expansion errors. The fixed path reopens once at the end. (A) Accept one final reopen: the same checks run on the same content, no known input reaches a per-record reopen failure after a successful expansion, and the predecessor's per-record reopen is most of its cost. (B) Keep the exact position by preparing and reopening a per-record copy after each expansion, at about the predecessor's cost. Recommendation A | Answered, option A. "INT 2026-11-12 under the user direction to handle F-X316: accept option A. The same checks run on the same content, no known input reaches it, and the predecessor returned a wrong document in that case anyway." The INT records it in `docs/sprints/CURRENT_SPRINT.md` in the F-X316 approval commit |

## INT clarification, references inside later record notes and comments, 2026-11-13

Recorded by the claude INT from independent microscope pass 1 (`~/rdocx-temp-custody-20261112/s961-f316-impl-1/reviews/F-X316-microscope-pass-1.md`, sha256 0f886063, 1 defect, 0 smells, 4 nitpicks). No user decision changes.

**Contract gap.** The inventory row for identities that later records must keep distinct covered body bookmarks and the references to them in the main body, but not the references inside a later record's imported notes and comments. When a fragment is imported, its note and comment copies already name the fragment's freshly allocated bookmarks. The section remap after the loop then renames the record's body bookmarks a second time and rewrites REF fields and `w:anchor` only in the main body. A probe with three records, each holding a footnote with `REF Target \h` and an anchor, returned `Ok` with body bookmarks `MailMerge1`, `MailMerge4` and `MailMerge5` but note references `MailMerge1`, `MailMerge2` and `MailMerge3`. The predecessor dropped later records' notes, so the dangling reference is new with this story and falls inside its promise that each record's notes resolve to its own content.

**Repair.** The section remap for records 2 and later also applies to that record's imported note and comment entries, so every REF field, `w:anchor` and bookmark reference in them follows the record's final body bookmark names. A new leg in the existing test, a three-record fragment with a footnote and a comment that each hold `REF Target \h` and an anchor, asserts that every reference in every record's note and comment resolves to a bookmark present in that record's body. The leg is RED on the current source and GREEN after the repair.

**Out of scope.** Region row fragments already rename twice in predecessor code at `field.rs:5460`. That path is outside this story and is logged as a finding. The A8 (c) byte parity check stays outside the test, as the approved plan states, and the HLD 04 style sentence is corrected to say an equal later style is reused rather than given a new identity.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the formal consumers F-X319 and F-X318, under the run-sprint dependency-prefix route. It actually passed predecessor RED and fixed GREEN on the 46 legs of `rich_section_merge_keeps_each_record_part_and_identity`, the F-X314 rerun list, mutants M1 to M13, the flat parity and F-X315 controls, strict lint, format and prose, a hash harness with 49 entries matching, and independent microscope passes 1 to 4, the last with 0 defects and its header route smell filed as F-X318. The provider source is integrated at `2b1283d0`, the squash of the reviewed worker head `6fb0b3f2`. The record companion remap that F-X319 and F-X318 extend is in that source. Every final sprint obligation stays pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
