# F-X310, Refuse unsavable characters in body paragraph text and run appends before publication

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression

The user routed this defect to a new S96.1 story on 2026-11-12 under Q-S961-INT-06, choosing a character-only refusal in its own labelled commit. Source facts below are pinned to canonical `sprint/s96.1` at 4f2eb0e6, whose product source equals 0d3b0698 and the F-X310 claim Base 90905bb6. Revision 2 answered design contract pass 1 (`.claude/reviews/F-X310-design-contract-pass-1.md`, 3 defects, 4 smells, 4 nitpicks) by finding ID. Pass 2 (`.claude/reviews/F-X310-design-contract-pass-2.md`) closed all eleven with 0 defects, 0 smells and 3 nitpicks, which revision 2 also applied. Revision 2 was approved by the claude INT on 2026-11-12 under the authorized /run-sprint workflow and implemented in worker `work/f-x310-claude` (diff sha256 a58eeda0, RED and GREEN recorded in the worker progress file). Microscope pass 1 of that diff (`.claude/reviews/F-X310-microscope-pass-1.md`) found 0 defects, 0 smells and 5 nitpicks.

Revision 3 answers Q-S961-INT-07. The revision 2 A4 inventory found that body `Paragraph.add_run(text)` and external `Paragraph.add_hyperlink(text, url)` also accept a character XML 1.0 cannot carry and fail only at save. The user widened F-X310 to refuse those two appends with the same character-only check, refusing only where a route accepts and then fails at save, and changing no route that already refuses. Revision 3 also folds microscope pass 1 nitpicks N1, N2, N3 and N5 into the implementation steps. N4 is a pre-existing HLD 10 statement routed to `/realign-docs` and stays out of scope. The revision 3 route inventory was executed read-only on the installed Base wheel (sha256 4513eff5) and the revision 2 wheel (sha256 325a9d9d) and is identical on both (`/private/tmp/s961-f310-impl-1/logs/inventory-base.json`, `inventory-fixed.json`). Design contract pass 3 (`.claude/reviews/F-X310-design-contract-pass-3.md`) found 0 defects, 2 smells and 3 nitpicks on the proposal (sha256 e8a4c927), all applied here. Revision 3 was approved by the claude INT on 2026-11-12. Revision 3.1 is an INT clarification from the revision 3 implementation evidence: Cell and Related appends refuse inside their checked Native edit before the new check, so A10 is a no-change control, the route-wide mutant (wheel 764ae9fb, every leg passing) is recorded as observationally equivalent, and the Problem text and HLD 10 sentence say so. No behaviour, placement or other acceptance row changes. Approval supplies no implementation or executed qualification.

## Problem

Python `Paragraph.text = value`, `Paragraph.add_run(value)` and `Paragraph.add_hyperlink(value, url)` with an external `url` on a body paragraph accept a character XML 1.0 cannot carry. The call returns, the held paragraph reads the bad text, and the next `to_bytes` fails at the OPC serializer with `PackageError` naming `/word/document.xml`, a line and a column. The read-only F-X286 investigation (`/private/tmp/s961-f286-remaining-investigation-1`, runs 15 to 20) observed this for the setter in all three memory policies. The revision 2 RED and A4 inventory observed it for all three entry points.

Cause, from source:
- `PyParagraph::set_text` (`crates/rdocx-py/src/paragraph.rs:969-990` at Base) validates the handle and resolves `paragraph_route`. It tries the local cell publisher for non-Related routes, which declines for Body, then calls `ParagraphLocation::edit` (`paragraph.rs:250-260`). For `ParagraphLocation::Body` that reaches `rdocx::Paragraph::set_text` (`crates/rdocx/src/paragraph.rs:928`), which refuses only unbalanced fields and lone move or custom XML range ends (`:2605-2631`) and performs no character check. `prepare_word_revision` and `commit_word_revision` then publish the candidate (`paragraph.rs:985-988`).
- `PyParagraph::add_run` (`paragraph.rs:1054-1056` at Base) and the external branch of `PyParagraph::add_hyperlink` (`:1059-1083`, `url` without a leading `#`) both call `PyParagraph::append_run` (`:588-678`). It validates the handle, stages an external relationship for a `url` (`:600-618`), edits the candidate through `ParagraphLocation::edit` with Native `rdocx::Paragraph::add_run` (`crates/rdocx/src/paragraph.rs:1068`, no check) or `add_hyperlink_with_tooltip` (`:1165-1195`, which checks only the tooltip, label `"hyperlink tooltip"`), resolves the publication route through `ParagraphLocation::native` (`paragraph.rs:642-646`) and publishes through `prepare_word_revision` with `WordPublication::ParagraphAppend` (`:647-648`).
- On the Body route that publication returns without meeting the serializer, so the character first fails at `to_bytes`. On the Cell and Related routes the append already refuses inside its checked Native edit, `edit_cell_paragraph` (`crates/rdocx/src/document.rs:38748`) or `edit_story_paragraph` through `replace_story_content` (`:38881`), with the OPC message, before the route resolution and the new check, and the bytes stay unchanged.
- `ParagraphLocation::Body(index)` indexes `Document::paragraphs`, which enters block content controls (`crates/rdocx/src/document.rs:39559-39568`). `ParagraphLocation::native` resolves only direct body paragraphs and paragraphs directly owned by a top-level block control (`Document::paragraph_story_location`, `crates/rdocx/src/document.rs:42055-42088`). A deeper Body-indexed paragraph raises `RdocxError` "paragraph has no checked physical owner" (`paragraph.rs:203-205`). So the defect reaches direct body paragraphs and paragraphs one level inside a block content control.

The sibling routes already refuse:
- Python `add_paragraph` and `insert_paragraph` call `PyDocument::refuse_non_xml_paragraph_text` (`crates/rdocx-py/src/document.rs:20077`, callers `:17895` and `:20098`) before any change. It delegates to Native `preflight_checked_paragraph` (`crates/rdocx/src/document.rs:41622-41630`). The control is `test_checked_body_insertion_index_precedes_namespace_refusal` (`crates/rdocx-py/tests/test_core.py:14546-14563`).
- `Cell.text` refuses inside its first callback.
- Cell paragraphs and Related story paragraphs refuse `Paragraph.text`, `add_run` and external `add_hyperlink` atomically at checked publication with `PackageError` and an OPC message naming the part, line and column.
- Internal links, `Paragraph.add_internal_hyperlink(text, bookmark)` and `Paragraph.add_hyperlink(text, "#bookmark")`, go through `PyParagraph::append_internal_run` (`paragraph.rs:528-586`) to Native `add_internal_hyperlink_at` (`crates/rdocx/src/document.rs:35686`). Its `append_internal_hyperlink_staged` (`:35629-35640`) refuses the text, the bookmark and the tooltip with `XmlError` labelled `"internal hyperlink"` before the bookmark name and existence checks, on every route.
- `Run.text` on a body run refuses atomically with `PackageError` at publication. `Document.add_hyperlink_to_story` refuses atomically with `PackageError`.

## Route inventory

Observed on the Base wheel and identically on the revision 2 wheel, with `"\x01"` as the text and `"ok"` as the valid control. "Accept then fail" means the call returns a `Run` and the next `to_bytes` raises `PackageError`. "Refuses" means the call raises and `to_bytes` returns the unchanged bytes.

| Placement | `add_run` | `add_hyperlink(text, "https://...")` | `add_hyperlink(text, "#bm")` | `add_internal_hyperlink(text, "bm")` |
|---|---|---|---|---|
| Body direct, `Document()` plus `add_paragraph` | Accept then fail | Accept then fail | Refuses, `XmlError` "internal hyperlink holds U+0001 at character 1" | Same |
| Body direct, `_replace_document_body` with a bookmark | Accept then fail | Accept then fail | Same `XmlError` | Same |
| Body, one level inside a block content control | Accept then fail | Accept then fail | Same `XmlError` | Same |
| Body, two levels inside block content controls | Refuses, `RdocxError` "paragraph has no checked physical owner", also for `"ok"` | Same | Same | Same |
| Cell, `add_table` and from XML | Refuses, `PackageError` "/word/document.xml holds U+0001 at line 1, column N" | Same `PackageError` | Same `XmlError` as Body | Same |
| Related, fixture `_fx286_related_p1` | Refuses, `PackageError` as Cell | Same | Same `XmlError` as Body | Same |

Only the four Body cells marked "Accept then fail" change in revision 3. Every other cell keeps its class and message.

Error order inventory on a direct body paragraph, all identical on both wheels:
- A stale handle raises `StaleElementError` first for `add_run`, `add_hyperlink` and `add_internal_hyperlink`.
- `add_hyperlink(text, anchor=...)` raises `NotImplementedError` naming `add_internal_hyperlink`, with or without `url`, before the url checks.
- `add_hyperlink(text)` without `url` raises `TypeError` before any text check.
- An external `add_hyperlink` with tooltip `"\x02"` raises `XmlError` "hyperlink tooltip holds U+0002", for valid and invalid text alike.
- An internal link with a missing or malformed bookmark name and `"\x01"` text raises `XmlError` "internal hyperlink" first, because the Native character check precedes the bookmark checks.
- An external URL is not character-checked anywhere. `add_hyperlink("ok", "https://example.com/\x01")` accepts and then fails at save in `/word/_rels/document.xml.rels`. That is a URL defect, outside this character-only text scope (see Open questions).
- A body holding the `_FX268_ALIAS` namespace alias accepts every body mutation, including valid `add_run("ok")`, and fails at save with `RdocxError` "cannot identify retained `sdt` nested namespace owner". That pre-existing namespace behaviour is outside the character-only scope and unchanged except that invalid text now refuses first, as it already does for `Paragraph.text`.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, lines 147 to 157, "No read or save admits a literal character XML 1.0 cannot carry". The rule says "Fallible free-text entry points refuse earlier, naming the one-based character position."
- `docs/hld/10-bindings-spec.md`, lines 672 to 690, the `Paragraph.text` setter paragraph, lines 1802 to 1803, the `Paragraph.add_hyperlink` sentence in the story links paragraph, line 4718, the checked insertion order rule ("Insertion bounds precede paragraph XML characters, which precede namespace refusal"), and line 4944, the internal link paragraph beginning "Paragraph.add_internal_hyperlink and first-character # URLs". Line numbers are at Base 90905bb6. The revision 2 worker diff moves lines after 683 down by four.
- `docs/hld/14-development-backlog.md`, F-X310.

## Approach

### Paragraph.text, unchanged from revision 2

In `PyParagraph::set_text`, after `paragraph_route` succeeds and only when `location` is `ParagraphLocation::Body(_)`, run the character check before the local cell attempt, the candidate clone, the Native edit and the revision:

```rust
if matches!(&location, ParagraphLocation::Body(_)) {
    oxml_core::xml::reject_non_xml_characters("paragraph text", text)
        .map_err(|error| crate::rdocx_to_pyerr(py, rdocx::Error::from(error)))?;
}
```

### add_run and external add_hyperlink, new in revision 3

In `PyParagraph::append_run`, select a label beside the existing operation name, and run the same Body-only check after the publication route resolves and before `prepare_word_revision`:

```rust
let (operation, label) = if url.is_some() {
    ("Paragraph.add_hyperlink", "hyperlink text")
} else {
    ("Paragraph.add_run", "run text")
};
let publication = crate::document::WordPublication::ParagraphAppend(
    location
        .native(&document.inner)
        .map_err(|error| crate::rdocx_to_pyerr(py, error))?,
);
if matches!(&location, ParagraphLocation::Body(_)) {
    oxml_core::xml::reject_non_xml_characters(label, text)
        .map_err(|error| crate::rdocx_to_pyerr(py, rdocx::Error::from(error)))?;
}
let prepared =
    document.prepare_word_revision(py, &candidate, operation, publication)?;
```

Everything before that point edits only the staging candidate from `clone_for_staging`, including the staged external relationship. `document.inner`, the revisions and every handle are unchanged until `commit_word_revision` and `install_inner`, so the refusal changes nothing observable.

**Placement rationale.** The check sits after every refusal `append_run` performs before publication, so no input that Base refuses before publication changes class or message. An input that would also fail a publication refusal (`prepare_word_revision`, `capture_prepared` or `bind_prepared`) now raises the character `XmlError` first, the same declared order as the setter. The inventory found no Body input of that kind (pass 3 S1). The new refusal fires only where the Body route would return and then fail at save. An early placement after `validate` would instead change two refused families: an invalid tooltip with invalid text (Base `"hyperlink tooltip"` message) and a two-level control paragraph with invalid text (Base `RdocxError` route refusal). The setter keeps its revision 2 placement because its approved order already puts the character refusal before the Native structural refusals.

**Labels.** `"run text"` for `add_run` and `"hyperlink text"` for external `add_hyperlink`. The repository has no existing label for appended run text. `"hyperlink text"` parallels the Native `"hyperlink tooltip"` label of the same external hyperlink path (`crates/rdocx/src/paragraph.rs:1172`). Internal links keep their existing Native `"internal hyperlink"` label. The resulting message is `OXML parsing error: invalid value: <label> holds U+XXXX at character N, a character XML 1.0 cannot carry`, with the one-based character position HLD 04 requires.

**Unchanged.** `append_internal_run`, `add_internal_hyperlink` and the `#bookmark` branch of `add_hyperlink` already refuse on every route and gain no check. The Cell and Related appends keep their publication refusal. `Run.text`, `add_equation`, `Document.add_hyperlink_to_story` and every Native method keep their behaviour.

### Shared

**Carrier (pass 1 D1).** `oxml_core` is not a direct dependency of rdocx-py at Base. Neither `rdocx` nor `rdocx-oxml` re-exports its `xml` module. This plan adds `oxml-core = { workspace = true }` to `crates/rdocx-py/Cargo.toml` `[dependencies]`. oxml-core is an internal workspace crate already in rdocx-py's graph through `rdocx` and `oxml-py-support`, which declares the same workspace dependency. So no third-party crate, version or feature is added, and the lockfile changes only rdocx-py's own dependency list. The rdocx to oxml edge is the permitted direction (`CLAUDE.md` layout, HLD 03).

`rdocx::Error::Oxml` wraps `rdocx_oxml::OxmlError`, which is the re-exported `oxml_core` error type (`crates/rdocx-oxml/src/lib.rs:33-35`). `rdocx::Error::from` is therefore the same conversion the `?` in `preflight_checked_paragraph` uses, so the Python class is `XmlError` with the same message shape `add_paragraph` raises.

**Rejected carrier.** `PyDocument::refuse_non_xml_paragraph_text` would need its visibility widened. It also always runs Native `refuse_unsavable_body_edit` on valid text, and that namespace probe is cached per Native document (`crates/rdocx/src/document.rs:41516-41524`). A freshly published candidate can therefore recompute the probe over the main part on the next assignment, which adds whole-part work to every valid edit, which runs against the open edit-cost criteria of Issues 437 and 445.

**Error order (pass 1 D2).** On the Body route after the change:

`Paragraph.text`:
1. Stale handle, from `validate`, unchanged.
2. Route errors from `paragraph_route`, unchanged.
3. The character refusal, `XmlError`, label `"paragraph text"`.
4. The Native `set_text` structural refusals: `RdocxError` for an unbalanced field paragraph or a lone range end.
5. Publication refusals from `prepare_word_revision`.

This is a deliberate order change for inputs that fail both 3 and 4 or both 3 and 5. Example: a paragraph of a multi-paragraph field assigned `"\x01"` raised `RdocxError` at Base and raises `XmlError` after this change. Valid text keeps every existing refusal unchanged. A6 pins it.

`add_run(text)` and external `add_hyperlink(text, url, tooltip=...)`:
1. Stale handle, from `validate` in `add_hyperlink` and again in `append_run`, unchanged.
2. `add_hyperlink` arguments, unchanged: `anchor` raises `NotImplementedError`, a missing `url` raises `TypeError`, and a `url` starting with `#` takes the internal link path, which keeps its own Native order.
3. For a `url`, the staged route read and relationship, unchanged. The URL itself is not checked.
4. The candidate edit, unchanged: an invalid tooltip raises `XmlError` `"hyperlink tooltip"`, and a Body index past the paragraph list raises `RdocxError`.
5. The publication route, unchanged: a two-level control paragraph raises `RdocxError` "paragraph has no checked physical owner".
6. The new character refusal, `XmlError`, label `"run text"` or `"hyperlink text"`.
7. Publication refusals from `prepare_word_revision`.

No input that Base refuses before publication changes class or message for the appends. A character refusal now precedes any publication refusal, as declared above. A9 pins the order.

Other boundaries:
- `Paragraph.text = None` stays the empty string, which is valid. `add_run("")` stays valid.
- Valid control characters tab, LF and CR are accepted by all three entry points and keep their Base bytes.
- Cell and Related routes keep their behaviour and messages for all three entry points.
- The Native `rdocx::Paragraph::set_text`, `add_run` and `add_hyperlink_with_tooltip` keep their Rust contracts and gain no character check.
- No new public API, type, module, file or flag. The only manifest change is the internal oxml-core dependency above.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Early refusal of non-XML characters in paragraph text | Python `Paragraph.text` setter, Body route, direct and one level inside a block content control | `oxml_core::xml::reject_non_xml_characters`, the same provider `preflight_checked_paragraph` uses for `add_paragraph` and `insert_paragraph` | Setter result, held paragraph text, held run usability, `to_bytes`, save and reopen |
| Refusal before publication of non-XML characters in appended run text | Python `Paragraph.add_run` and external `Paragraph.add_hyperlink`, Body route, direct and one level inside a block content control | Same provider, label `"run text"` or `"hyperlink text"`, after every existing refusal of `append_run` | Call result, held paragraph text and run count, held run usability, `to_bytes`, save and reopen |
| Unchanged, already refusing | `Paragraph.text`, `add_run` and external `add_hyperlink` on Cell and Related routes | Existing checked publication refusal | Refusal class `PackageError` and OPC message family, unchanged bytes |
| Unchanged, already refusing | `add_internal_hyperlink` and `add_hyperlink(text, "#bookmark")` on every route | Native `append_internal_hyperlink_staged`, label `"internal hyperlink"` | Refusal class `XmlError` and exact message, unchanged bytes |
| Unchanged, inventory only | `Run.text`, `Document.add_hyperlink_to_story`, external URL characters, namespace-alias bodies | Their existing publishers | Recorded in the progress file, not repaired here |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `Paragraph.text` Body, invalid character | Each sample raises `rdocx.XmlError` whose `str()` equals the `str()` of the error `doc.add_paragraph(sample)` raises on a fresh document (pass 1 N1). Samples: `"\x01"`, `"\x00"`, `"ok\x0b"`, `"\U0001F600\x01"` (an astral prefix, so the character position 2 differs from UTF-16 and byte offsets), `"\ufffe"` and `"\uffff"` (pass 1 N2). Afterwards `to_bytes()`, the held paragraph text and a held run's `text` are unchanged and usable, and save and reopen succeed | HLD 04:147-157, `oxml-core/src/xml.rs:39-52`, `:391-396` | A1 |
| `Paragraph.text` Body, valid text | Tab, LF, CR, astral and BMP text produce the same saved document XML as the Base wheel for the same edit, and the held paragraph reads the assigned text with CR read back as LF | Same provider, `is_xml_1_0_character` | A2 |
| `Paragraph.text` error order | A stale handle raises `StaleElementError` before the character check. A multi-paragraph field paragraph raises `XmlError` for `"\x01"` and still `RdocxError` matching `field` for valid text | `paragraph.rs:970`, `rdocx/src/paragraph.rs:2605-2631`, HLD 10:4718 | A3, A6 |
| `add_run` and external `add_hyperlink` Body, invalid character | Each A1 sample raises `rdocx.XmlError` whose `str()` equals `OXML parsing error: invalid value: <label> holds <position>, a character XML 1.0 cannot carry`, label `run text` or `hyperlink text`, position from the A1 table. Bytes, held paragraph text, paragraph run count and a held run are unchanged, and save and reopen succeed | HLD 04:147-157, same provider | A7 |
| Appends Body, valid text | Tab, LF, CR, astral and BMP text append a run reading exactly the given text, the paragraph reads `"held body" + text`, and the saved document XML equals the Base wheel for the same append | Same provider | A8 |
| Append error order | Stale, `anchor`, missing `url`, invalid tooltip and two-level route refusals keep their Base class and message with `"\x01"` text. The character refusal follows them | `paragraph.rs:588-678`, `:1059-1083`, `rdocx/src/paragraph.rs:1172` | A9 |
| Appends Cell and Related | `PackageError` with "holds U+0001 at line", unchanged bytes, no `run text` or `hyperlink text` label | Checked Native edit, before the new check | A10 |
| Internal links, every route | `XmlError` exactly "OXML parsing error: invalid value: internal hyperlink holds U+0001 at character 1, a character XML 1.0 cannot carry", unchanged bytes | `rdocx/src/document.rs:35629-35640` | A11 |

## Dependency readiness

None. The story touches `crates/rdocx-py/src/paragraph.rs`, `crates/rdocx-py/Cargo.toml`, `Cargo.lock`, `crates/rdocx-py/tests/test_core.py`, HLD 10 and HLD 14. F-X298 and F-X286 also edit rdocx-py. Claim it from the current canonical Base and integrate it after merged-tree checks. The edits are local to one setter and one private append helper.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | A direct body paragraph of a new `Document()` with one run, and a body paragraph one level inside a block content control built with `_replace_document_body`. Set `text` to each invalid sample | `XmlError` with exactly the `add_paragraph` message for the same text, naming the one-based position. Unchanged `to_bytes()`, unchanged held paragraph text, and a held `Run` from before the call still reads its old text without `StaleElementError` (pass 1 S2). Save and reopen succeed | Python installed | Legs `direct`, `block_control` of `test_body_paragraph_text_refuses_non_xml_characters` | Final installed Python suite |
| A2 | Valid texts: tab, LF, CR, an astral character and plain BMP text, both placements | Held paragraph reads the text with CR as LF (microscope N2). Saved `word/document.xml` digest equal between the Base wheel run and the fixed wheel run, both recorded in the progress file (pass 1 S3) | Python installed | Leg `valid` | none |
| A3 | Held paragraph made stale by `document.insert_section(0)`, as at `test_core.py:138-141` (pass 1 N3), then `text = "\x01"` | `StaleElementError` as at Base, unchanged bytes | Python installed | Leg `stale` | none |
| A4 | Revision 2 inventory of body `Run.text`, `add_run`, `add_hyperlink` with `"\x01"` | Recorded. Its `add_run` and `add_hyperlink` findings became A7 to A11 under Q-S961-INT-07 | Python installed | Recorded diagnostic in the progress file | Closed by revision 3 |
| A5 | Cell paragraph `text = "\x01"` and Related story paragraph `text = "\x01"` (fixture `_fx286_related_p1`) | `PackageError` by exact type, the Base class recorded at the revision 2 RED, with a message matching `holds U\+0001 at line` and not matching `paragraph text holds`. `to_bytes()` unchanged (pass 1 D3, pass 2 N1) | Python installed | Legs `cell`, `related`. GREEN on both wheels, RED for a route-wide setter check (recorded, mutant wheel 9d8bb211) | none |
| A6 | Multi-paragraph field document from `test_core.py:4580-4590` | `"\x01"` raises `XmlError` (Base raised `RdocxError`, the declared order change). `"Rewritten"` still raises exactly `RdocxError` matching `field`. Bytes unchanged in both cases | Python installed | Leg `field` | none |
| A7 | The A1 placements, each A1 sample, through `add_run(sample)` and `add_hyperlink(sample, "https://example.com/")` | `XmlError` whose `str()` is exactly `OXML parsing error: invalid value: run text holds <position>, a character XML 1.0 cannot carry` for `add_run` and the same with `hyperlink text` for `add_hyperlink`. Unchanged `to_bytes()`, paragraph text `"held body"`, one run, and the held run reads `"held body"`. Save and reopen succeed | Python installed | Legs `append_direct`, `append_block_control`. RED on Base (`DID NOT RAISE XmlError`), GREEN on the fixed wheel | Final installed Python suite |
| A8 | The A2 texts through `add_run` and external `add_hyperlink`, both placements | The returned run reads exactly the text, CR kept. The paragraph reads `"held body" + text`. Saved `word/document.xml` is equal across two in-run constructions and its digest equals the Base wheel, recorded in the progress file | Python installed | Leg `append_valid`. GREEN on both wheels. Digests compared by the scratch script over the test's own helpers | none |
| A9 | Direct body paragraph with `"\x01"` text: stale handle for `add_run` and `add_hyperlink`, `add_hyperlink(..., anchor=paragraph)`, `add_hyperlink(text)` without `url`, external `add_hyperlink` with tooltip `"\x02"`, and `add_run` and `add_hyperlink` on a two-level control paragraph. Last, plain `add_run("\x01")` | In that order: `StaleElementError`, `NotImplementedError` matching `add_internal_hyperlink`, `TypeError` matching `add_hyperlink\(text, url\)`, `XmlError` matching `hyperlink tooltip holds U\+0002`, `RdocxError` matching `no checked physical owner`. Bytes unchanged after each. The last raises `XmlError` matching `run text holds U\+0001 at character 1,` | Python installed | Leg `append_order`. RED on Base at the last step, GREEN on the fixed wheel, RED for an early placement (tooltip and route steps) | none |
| A10 | Cell (`add_table(1, 1)`) and Related (`_fx286_related_p1`) paragraphs, `add_run("\x01")` and `add_hyperlink("\x01", "https://example.com/")` | `PackageError` by exact type, message matching `holds U\+0001 at line`, not matching `(run\|hyperlink) text holds`. `to_bytes()` unchanged | Python installed | Leg `append_cell_related`. GREEN on both wheels. A no-change control only. At the approved placement a route-wide append check is observationally equivalent, because Cell and Related refuse inside their checked Native edit first, so no mutant discriminates it (INT clarification, revision 3.1) | none |
| A11 | Body direct and one-level control paragraphs with a `bm` bookmark, a Cell paragraph and a Related paragraph, through `add_internal_hyperlink("\x01", "bm")` and `add_hyperlink("\x01", "#bm")` | `XmlError` whose `str()` is exactly `OXML parsing error: invalid value: internal hyperlink holds U+0001 at character 1, a character XML 1.0 cannot carry`. `to_bytes()` unchanged | Python installed | Leg `append_internal`. GREEN on both wheels, RED for a check added to `append_internal_run` | none |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Direct and block-control Body paragraphs. First, interior and astral-prefixed invalid characters. NUL, U+FFFE and U+FFFF | Refusal with the one-based character position and the `add_paragraph` message | A check keyed on direct paragraphs only (`index_path().len() == 1`), a C0-only check, or a byte or UTF-16 position |
| C2 | Body valid control characters (tab, LF, CR) | Accepted, bytes equal to Base, held text reads the assigned text | An over-broad check that rejects every control character, or a setter that returns early for valid text |
| C3 | Stale handle and invalid text | Stale error first | A check placed before `validate` |
| C4 | Cell and Related with `"\x01"` | Base message family kept | A route-wide check that changes their messages |
| C5 | Field paragraph with invalid and with valid text | `XmlError`, then `RdocxError` | A check placed after the Native edit, or one that swallows structural refusals |
| C6 | `add_run` and external `add_hyperlink`, direct and block-control Body, every C1 sample | Refusal naming `run text` or `hyperlink text` and the one-based position, nothing changed | No append check, one label for both, a direct-only check, a refusal after `commit_word_revision` (held run must still read) |
| C7 | Appends with tab, LF, CR, astral and BMP text | Accepted with exact read-back and Base bytes | An over-broad control-character check, or an append that drops CR |
| C8 | Appends with stale, `anchor`, missing `url`, invalid tooltip and two-level route, each with invalid text | Base refusal for each, character refusal only afterwards | A check right after `validate` (tooltip and route steps would raise `run text` or `hyperlink text`), or a check in `add_hyperlink` before its argument checks |
| C9 | Cell and Related appends with `"\x01"` | `PackageError` OPC family kept | A check placed before the Native edit on those routes |
| C10 | Internal links on every route with `"\x01"` | Exact Native `internal hyperlink` message kept | A new check in `append_internal_run` or in `add_hyperlink` before the `#` dispatch |

## Rejected alternatives

- `preflight_checked_paragraph` on the Body route. It would also add a body namespace refusal, which the user's character-only decision excludes.
- Reusing `PyDocument::refuse_non_xml_paragraph_text`. It would widen visibility, and it runs the namespace probe on every valid edit (see Approach).
- A character check inside Native `rdocx::Paragraph::set_text`, `add_run` or `add_hyperlink_with_tooltip`. That would change the Native model contract for every Rust caller.
- Applying the check to every route. That would change the Cell and Related error messages for no atomicity gain.
- Copying the XML character predicate into rdocx-py. That would give the rule two definitions.
- The append check right after `validate`, mirroring the setter. It would change the Base message of an invalid tooltip with invalid text and the Base class of a two-level control paragraph with invalid text, both already refused.
- The check inside the `append` closure. It would still precede the two-level route refusal and would run inside the Native edit callback.
- A single `"run text"` label for both appends. External `add_hyperlink` text is link text, and its sibling tooltip check already says `"hyperlink tooltip"`.
- Checking the external URL. It is a separate value with its own failure part (`document.xml.rels`) and is outside the character-only text decision. It is reported to INT instead.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `test_body_paragraph_text_refuses_non_xml_characters`, all legs, against the installed Base wheel 4513eff5 (product source unchanged, test file from the revised worker), with the wheel hash recorded | RED: `direct`, `block_control`, `field`, `append_direct`, `append_block_control` and `append_order` fail with the recorded assertions. `valid`, `stale`, `cell`, `related`, `append_valid`, `append_cell_related` and `append_internal` pass. A2 and A8 digests recorded |
| local scoped | regression | Same test against an installed wheel built fresh from the fixed source in its own target | GREEN: every leg, and A2 and A8 digests equal to the Base run |
| local scoped | regression | Same test against mutant wheels, each from its own export and target: early append check after `validate`, and a check added to `append_internal_run` before its Native `add_internal_hyperlink_at` call, where it can fire (pass 3 N2) | RED exactly in `append_order` and `append_internal` respectively, every other leg passing |
| local scoped | regression | `test_checked_body_insertion_index_precedes_namespace_refusal`, `test_paragraph_text_setter_rejects_every_paragraph_of_a_multi_paragraph_field`, `test_paragraph_text_setter_replaces_runs_and_keeps_format_and_comments`, `test_hyperlinks_are_added_to_paragraphs_and_stories`, `test_issue432_hyperlink_style_and_numbering_survive_real_publishers`, `test_fx202_heading_links_reuse_bookmark_and_reject_foreign_stale_targets` and every parameter of `test_repeated_add_run_does_not_reread_every_changed_piece`, which shows the append check adds no whole-part reread | Unchanged on both wheels |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo check -p rdocx-py --all-targets`, strict clippy on rdocx-py, `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | Complete installed Python suite, WASM check and hash harness in `/verify --full` | Unchanged except the new legs |

Test gate: regression.

## HLD impact

- `docs/hld/10-bindings-spec.md`, in the `Paragraph.text` paragraph at lines 672 to 690 (pass 1 N4): body and block-control paragraph assignment refuses a character XML 1.0 cannot carry with `XmlError` before the edit, as `add_paragraph` does. It precedes the unbalanced field and lone range refusals and leaves the document unchanged. Implemented in revision 2 as: "Assignment to a body paragraph, direct or one level inside a block content control, refuses a character XML 1.0 cannot carry with `XmlError` before the edit, as `add_paragraph` does. That refusal precedes the unbalanced field and lone range refusals below and leaves the document unchanged."
- `docs/hld/10-bindings-spec.md`, after "which adds a main-document link relationship and returns the new hyperlink run." in the story links paragraph: "On a body paragraph, direct or one level inside a block content control, `Paragraph.add_run(text)` and an external `Paragraph.add_hyperlink(text, url)` refuse a `text` character XML 1.0 cannot carry with `XmlError` naming `run text` or `hyperlink text` and the one-based character position. The refusal follows the handle, argument, tooltip and route refusals and leaves the document unchanged. Table-cell and related-story appends already refuse inside their checked edit, and internal links keep their `internal hyperlink` refusal."
- `docs/hld/14-development-backlog.md`, the F-X310 entry: retitle to "Refuse unsavable characters in body paragraph text and run appends before publication" and add `10-bindings-spec.md` story links paragraph to its spec reference line, and replace the sentence that requires refusal "before any candidate edit" with "the existing add_paragraph character message" so it reads: "Refuse such text on the body Paragraph.text route before any candidate edit or revision, with the existing add_paragraph character message. Q-S961-INT-07 widened the story to body `Paragraph.add_run` and external `Paragraph.add_hyperlink`, which refuse after their existing pre-publication refusals and before publication, with the labels `run text` and `hyperlink text`, leaving routes that already refuse unchanged." (pass 3 S2) The matching `BACKLOG.md` and `CURRENT_SPRINT.md` title rows are canonical tracker metadata that the INT records.

## Risk routing

`.claude/skills/risk-routing.md`, row "WASM or PyO3 bindings" (pass 1 S4): read HLD 10, run `cargo check --target wasm32-unknown-unknown -p rdocx-wasm -p rpptx-wasm` at the final gate (unaffected, since rdocx-py is not in the WASM graph), and keep `--exclude rdocx-py --exclude rpptx-py` on workspace tests. Row "Crate dependency graph": the new rdocx-py to oxml-core edge is the permitted rdocx to oxml direction. No parser, serializer, namespace or layout path changes. No public signature, stub or `__all__` changes.

## Hash harness

Unchanged. `scripts/hash_harness.py` does not run rdocx-py, so it gives no evidence for these entry points (pass 1 S3). A2 and A8 are the byte evidence.

## Implementation checklist

- [x] RED on an installed wheel built from the Base, with the wheel hash and A2 digests recorded (revision 2, wheel 4513eff5)
- [x] Add the oxml-core workspace dependency and the Body-only character check in `PyParagraph::set_text` (revision 2)
- [x] GREEN on an installed wheel built from the fixed source, with A2 digests equal (revision 2, wheel 325a9d9d)
- [x] A4 inventory recorded (revision 2), widened into A7 to A11 by revision 3
- [x] HLD 10 `Paragraph.text` sentence (revision 2)
- [x] Microscope N1: write the six `_FX310_INVALID` keys and the `_FX310_VALID` BMP sample as ASCII escapes (`"\ufffe"`, `"\uffff"`, `"\u00e9\u4e2d"`). The worker file currently holds literal U+FFFE, U+FFFF, U+00E9 and U+4E2D, so make this edit with a byte-level writer whose own source is ASCII, and confirm `LC_ALL=C grep -n '[^ -~]'` finds nothing in the F-X310 block
- [x] Microscope N2: in the `valid` leg assert `paragraph.text == text.replace("\r", "\n")`
- [x] Microscope N3: the `set_text` comment says "direct or one level inside a block content control", matching HLD 10
- [x] Add the `(operation, label)` selection and the Body-only check in `PyParagraph::append_run` after the publication route and before `prepare_word_revision`, with a comment naming the placement rationale
- [x] Add legs `append_direct`, `append_block_control`, `append_valid`, `append_order`, `append_cell_related` and `append_internal` to the existing parametrized test, reusing `_FX310_INVALID`, `_FX310_VALID`, `_fx310_body_paragraph`, `_fx286_related_p1` and `_fx286_related_item`. Body fixtures for `append_internal` carry a `bm` bookmark
- [x] RED on the installed Base wheel 4513eff5 with the revised test file in a Base export, then GREEN on a fresh fixed wheel in a new target, then the two discriminating mutant wheels plus the recorded route-wide equivalence wheel, each in its own export and target
- [x] Microscope N5: record each pytest run's actual process exit and JUnit counts from the run itself into `RUNS.json`, not as literals
- [x] A8 digests recorded and equal between Base and fixed, across two runs each
- [x] HLD 10 append sentence and HLD 14 F-X310 entry
- [x] Labelled behaviour commit `F-X310, refuse non-XML characters in body paragraph text and run appends`, one commit, with the `Tests,` and `Harness,` trailer lines (pass 3 N3)

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-06 | F-X310 all | Route the defect to a new S96.1 story, character-only, with its own labelled commit | Answered by the user on 2026-11-12 |
| Q-S961-INT-07 | F-X310 A7 to A11 | Widen F-X310 to body `add_run` and external `add_hyperlink`, character-only, refusing only where a route accepts and then fails at save, leaving every refusing route unchanged | Answered by the user on 2026-11-12, relayed by the claude INT |
| Q-S961-INT-08 | none in F-X310 | An external `add_hyperlink` URL holding a character XML 1.0 cannot carry accepts on a body paragraph and fails at save in `/word/_rels/document.xml.rels`. Recommendation: register it as a separate defect rather than widen F-X310 again, since the user's decision covers text characters only | Open, for the INT. Not blocking F-X310 |
