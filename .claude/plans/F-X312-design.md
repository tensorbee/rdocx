# F-X312, Preserve tab, line feed and carriage return in hyperlink relationship targets

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X311
**Test gate**: regression

The user routed this defect to a new S96.1 story under Q-S961-INT-11 on 2026-11-12, registered at bb20f40f. Draft revision 2 records the user's answers of 2026-11-12, relayed by the claude INT: Q-S961-INT-13 chose exact round trip, Q-S961-INT-14 accepted the shared `oxml-opc` fix, and Q-S961-INT-15 is routed to the separate story F-X314. Revision 1 is kept as `/private/tmp/s961-f312-design-1/F-X312-design.rev1.md` (sha256 9bbdd1be). Draft revision 3 answers design contract pass 1 (`.claude/reviews/F-X312-design-contract-pass-1.md`, 0 defects, 2 smells, 3 nitpicks) by finding ID. Revision 2 is kept as `/private/tmp/s961-f312-design-1/F-X312-design.rev2.md` (sha256 886bfde4). Source facts are pinned to canonical `sprint/s96.1` at 49753f76, which completes F-X311. `git diff --stat 972180c0 49753f76` touches only `.claude/plans/F-X311-design.md`, `docs/sprints/BACKLOG.md` and `docs/sprints/CURRENT_SPRINT.md`, and `crates`, `docs/hld` and `.claude/commands` are unchanged, so every line cited below holds at 49753f76. Revision 2 was pinned at 972180c0. Between a9214f07, which integrates F-X311, and 972180c0 only `.claude/plans/F-X298-design.md`, `docs/sprints/BACKLOG.md`, `CURRENT_SPRINT.md`, `SPRINT_PLAN.md` and the HLD 14 entries from line 9371 on (F-X313 to F-X315) changed. `git diff --quiet a9214f07 972180c0` is clean for `crates`, `docs/hld/04-opc-and-packaging.md` and `docs/hld/10-bindings-spec.md`, and the F-X312 entry at HLD 14 lines 9359 to 9369 is unchanged, so every product and HLD line cited below at a9214f07 is identical at 972180c0. Probes ran read-only on the installed F-X311 fixed wheel (sha256 3344584e, `/private/tmp/s961-f311-impl-1/wheels-fixed`, venv `/private/tmp/s961-f311-impl-1/venv-fixed`), whose product source equals a9214f07. It is therefore the predecessor wheel for this story. Scripts and logs are under `/private/tmp/s961-f312-design-1`: `scripts/run_whitespace_inventory.py` wrote `logs/whitespace-inventory-a9214f07.json` and its digest `logs/whitespace-inventory-a9214f07.summary.txt`, `scripts/oracle_normalization.py` wrote `logs/oracle-normalization.json`, and `scripts/python_docx_oracle.py` wrote `logs/python-docx-oracle.json`. The probes import `test_core.py` from a copy of the a9214f07 file in `tests/` with `-B`, so no tracked file and no `__pycache__` in the tree was written.

Revisions 3 and 4 answered design contract passes 1 and 2 (`.claude/reviews/F-X312-design-contract-pass-1.md`, 0 defects, 2 smells, 3 nitpicks, and `-pass-2.md`, 1 defect). Revision 3 is kept as `/private/tmp/s961-f312-design-1/F-X312-design.rev3.md`. Contract pass 3 (`-pass-3.md`) closed every finding with 0 defects, 0 smells and 1 nitpick, which this header applies. Approved by the claude INT on 2026-11-12, pinned at 49753f76 where F-X311 is done at its local provider checkpoint.

## Problem

A hyperlink URL holding a tab, line feed or carriage return is legal XML 1.0 (HLD 04:147-157 admits them) but is not preserved. Python `Paragraph.add_hyperlink(text, url)` on a body paragraph returns, the live `Hyperlink.url` is exact, and the saved and reread URL holds a space. On a related-story, header, footer, note or comment paragraph the call raises `RdocxError` "authored hyperlink relationship was lost" with unchanged bytes. `Document.add_hyperlink_to_story` and `Document.set_hyperlink_url` return, but the live URL already reads a space. An opened document whose relationship part already holds `&#9;` reads the tab correctly, then silently loses it as soon as any edit regenerates that relationship part.

Root cause, from source at a9214f07, is the shared writer only:
- `oxml_opc::relationship::Relationships::to_xml` (`crates/oxml-opc/src/relationship.rs:553-589`) writes each attribute with `push_attribute((&str, &str))` (`:577-581`). quick-xml 0.41.0 converts that tuple with `escape` (`src/events/attributes.rs:437-458`), which replaces only `<`, `>`, `&`, `'` and `"` (`src/escape.rs:115-117`). A tab, line feed or carriage return is written literally.
- Every reader applies XML 1.0 attribute value normalization, which is correct and stays: `parse_relationship` (`relationship.rs:1095-1122`, `decoded_and_normalized_value` at `:1101-1103`), the splice parser `relationship_xml` (`:992-995`) and Flat OPC `push_relationship` (`crates/rdocx/src/flat_opc.rs:1037-1040`). quick-xml's `normalize_attr_step` (`src/escape.rs:742-829`) appends a character reference's character and turns a literal tab, line feed or carriage return into a space, after end-of-line handling makes a literal CRLF one line feed. Expat agrees independently (`logs/oracle-normalization.json`: literal tab, LF, CR and CRLF read `a b`, `&#9;`, `&#x9;`, `&#10;`, `&#13;` and `&#13;&#10;` read their characters).
- The model keeps the exact string until something serializes. The body routes (`Document::add_hyperlink_relationship` and its F-X311 siblings, `crates/rdocx/src/document.rs:43126-43195`) stage into the model without serializing, so the live value is exact until save. Every route that rereads a staged package sees the space at once: the cell edit, `add_hyperlink_to_story` (`:35916-35917`), `edit_story_hyperlink` for `set_hyperlink_url` (`:39093`) and `add_hyperlink_relationship_to_story`, whose exact-target match after `prepare_and_reopen_staged` (`:35959`) finds nothing and raises "authored hyperlink relationship was lost" (`:35972`).

No rdocx, binding or reader code is at fault. The fix is the escaping in the one shared writer.

## Writer and reader inventory

"Live" is `Hyperlink.url` or the Native reader right after the call. "Saved" is the literal Target attribute in the saved relationship part. "Reread" is the URL after `Document.from_bytes(document.to_bytes())`. Python rows were observed on the predecessor wheel with the samples `a\tb`, `a\nb`, `a\rb`, `a\r\nb`, `a\t\tb`, `\t...ab\t` and the control `a b` (`logs/whitespace-inventory-a9214f07.json`). The control row is exact on every route.

### Python writers

| Writer and placement | Native path reached | Outcome at a9214f07 |
|---|---|---|
| `Paragraph.add_hyperlink(text, url)`, body direct and one level inside a block content control | `add_hyperlink_relationship` (`crates/rdocx-py/src/paragraph.rs:614`) | Returns. Live exact. Saved literal. Reread with spaces, `a\r\nb` as one space |
| Same, table cell (`add_table(1, 1)` and from XML) | `add_hyperlink_relationship`, then `edit_cell_paragraph` | Returns. Live already spaced. Saved literal. Reread spaced |
| Same, Related cell (`_fx286_related_p1`), header, footer, footnote, endnote, comment | `add_hyperlink_relationship_to_story` (`paragraph.rs:611`) | **Raises** `RdocxError` "authored hyperlink relationship was lost", bytes unchanged |
| `Document.add_hyperlink_to_story(story, text, url)`, body, header, footer, footnote, endnote, comment | Native `add_hyperlink_to_story` (`document.rs:35882-35934`) | Returns. Live spaced. Saved literal. Reread spaced |
| `Document.set_hyperlink_url(hyperlink, url)`, body, cell, header, footer, footnote, endnote, comment (in place), python-docx shared relationship and `w:anchor` link (new relationship) | Native `set_hyperlink_url` (`document.rs:38970-38977`) through `edit_story_hyperlink`, in place at `:39045` or new at `:39054` | Returns. Live spaced. Saved literal. Reread spaced |
| `Document.from_html`, `insert_html`, `href` holding `&#9;`, `&#10;` or a literal tab inside | `safe_hyperlink` (`crates/rdocx/src/html.rs:2453-2469`) refuses ASCII whitespace after `trim` | Link dropped with its diagnostic. A leading or trailing tab is trimmed and the link kept. Correct today, unchanged |
| `Document.from_markdown`, `[x](<...\t...>)` or `[x](...&#9;...)` | Markdown percent-encodes the destination | Stored `%09`. Correct today, unchanged |
| `Document.insert_document(source, at=...)` with a source whose target holds `&#9;` | Fragment import copies the target (`document.rs:32847`, `crates/rdocx/src/field.rs:6161`, `:6193`) | Returns. Live and reread spaced |

### Opened documents

| Source relationship part | Outcome at a9214f07 |
|---|---|
| `Target` holding `&#9;`, `&#10;`, `&#13;` or `&#x9;`, in `word/_rels/document.xml.rels` or `word/_rels/header1.xml.rels` | Reads exact. A save without edits keeps the part bytes (`to_xml` returns its source, `relationship.rs:555-558`) |
| Same, then a body `add_hyperlink` (regenerates the main relationship part) | The existing target is rewritten literally and rereads spaced. **Silent data loss** |
| Same, then a header `add_hyperlink_to_story` (regenerates the header relationship part) | The existing header target is live and reread spaced. **Silent data loss** |
| Same, then `insert_document` into a fresh destination | The copied target rereads spaced |
| `Target` holding a literal tab | Reads as a space, which is correct XML. Regeneration writes the space. Correct today, unchanged |

### Native writers and other consumers of the shared writer

| Writer or consumer | Path | Outcome at a9214f07 |
|---|---|---|
| `add_hyperlink_relationship`, `try_add_hyperlink_relationship`, `append_hyperlink`, `try_append_hyperlink` (`document.rs:43126-43195`) | Stage into the main relationship set, no reread | Live exact, save literal, reread spaced. Observed through the Python body route, which reaches `add_hyperlink_relationship` |
| `add_hyperlink_relationship_to_story` (`:35937-35975`) | Staged reread, exact match | `Error::Other("authored hyperlink relationship was lost")` (`:35972`). Observed through Python |
| `add_hyperlink_to_story` (`:35882-35934`), `set_hyperlink_url` (`:38970`) | Staged reread | Live and reread spaced. Observed through Python |
| `add_html_hyperlink_relationship_to_story` (`:32105-32117`) | HTML only | Unreachable with whitespace, `safe_hyperlink` drops it first |
| Mail merge source (`field.rs:21806-21821`) | `validate_mail_merge_external_uri` (`:20877-20886`) | Refuses ASCII whitespace (`:20921-20928`). Unchanged |
| Comparison (`crates/rdocx/src/comparison.rs:2134`) | Copies a target with `add_external` | Same literal loss on save |
| Flat OPC save (`flat_opc.rs:455-470`) | Embeds `to_xml` bytes through `copy_xml_without_declaration` (`:538-553`), which copies attribute bytes verbatim | Same literal loss on Flat OPC reread |
| rpptx `set_shape_hyperlink_at`, `set_run_hyperlink`, `set_cell_run_hyperlink` (`crates/rpptx/src/lib.rs:13722-13746`, `:13938-13966`, `:13973`) | Refuse `char::is_control` before any change | A tab, LF or CR is refused. Unchanged, python-pptx parity is that story family's contract |
| rpptx opened decks whose slide relationships already hold `&#9;`, then a run click edit (`set_run_hyperlink`, `lib.rs:13938-13966`, through `set_run_click` at `:14085`, which adds with `add_external` at `:14184` and installs with `set_part_rels` at `:14242`) or a shape click edit (`set_shape_click_action`, `:13805-13921`, `add_external` at `:13846`) | Regenerates the slide relationship part with `to_xml` | Same silent loss, by source (pass 1 N2) |
| `Relationships::rebind_for_import` (`relationship.rs:297-449`), rpptx only | Refuses a control character in `Type` or `Target` (`:306-318`) and any result that does not reread equal (`:444-446`) | Refuses consistently. Unchanged |
| rpptx chart data replacement, `chart_relationships_candidate` (`crates/rpptx/src/lib.rs:15326-15463`), called at `:14997-14999` | Starts from `original.to_xml()`, splices a changed internal `Target` (`:15404-15414`) and appends new records built with `quick_xml::escape::escape` only (`:15442-15446`), then rereads with `Relationships::from_xml` | Untouched records keep their bytes, so an opened `&#9;` survives, and a regenerated original now carries references through `to_xml`. Its new and retargeted values are internal chart and workbook part names, which hold no tab, LF or CR. Unchanged code (pass 1 N1) |
| rpptx layout relationship insertion, `edit_master_layout_relationship` (`lib.rs:16320-16453`) | Splices one record built with `quick_xml::escape::escape` only (`:16431-16437`), rereads and compares with the expected items (`:16439-16452`) | Untouched records keep their bytes, so an opened `&#9;` survives. A new value holding a tab would reread spaced and be refused by the comparison, consistently. Its value is an internal layout part name. Unchanged code (pass 1 N1) |
| Digital signature relationship transform (`crates/oxml-opc/src/signature.rs:995-1012`) | Own canonical writer, `escape_attribute` (`:1460-1471`) already writes `&#x9;`, `&#xA;`, `&#xD;` | Correct, separate output, unchanged |
| `oxml-sml`, `oxml-chart` and every other package save | `OpcPackage` serialization (`crates/oxml-opc/src/package.rs:999-1015`, `:1357-1363`) calls `to_xml` | Same rule. No authoring path of theirs holds these characters. An opened workbook or chart package whose relationship values hold a reference and whose relationship part they regenerate gains the same preservation, within Q-S961-INT-14 (pass 1 N1) |

### Readers

`Relationships::from_xml`, `relationship_xml` and Flat OPC `parse_relationships` normalize as XML 1.0 requires and stay unchanged. The facade readers `Document::hyperlink_url` (`document.rs:43285`), `hyperlink_url_for_story` (`:36741`), `links` (`:54681`), `story_links` (`:34957`), Python `Hyperlink.url` and `Document.hyperlinks`, rpptx `hyperlink_address` (`lib.rs:13608`), and the HTML, Markdown, EPUB and PDF exporters read the model value. They gain no new value class, because a tab-bearing target already reaches them from a live body route document before save and from an opened document holding `&#9;`.

### Compatibility fact

python-docx 1.2.0 on lxml 6.1.3 (`logs/python-docx-oracle.json`, `part.relate_to(url, RT.HYPERLINK, is_external=True)`) writes `Target="https://example.com/a&#9;b"`, `a&#10;b`, `a&#13;b` and `a&#13;&#10;b`, keeps `a b` literal, and rereads each exactly. Decimal references are also the workspace precedent for attribute values (`crates/rpptx-oxml/src/namespace.rs:306-310`, `presentation.rs:228-231`, `connector.rs:1028-1031`, `crates/rdocx/src/bibliography.rs:1461`) and the F-X290 mail merge settings writer pinned by `crates/rdocx/tests/integration_test.rs:36380-36385`.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, lines 142 to 157, relationship XML validation and "No read or save admits a literal character XML 1.0 cannot carry", which admits tab, LF and CR.
- `docs/hld/04-opc-and-packaging.md`, lines 603 to 608, `Relationships::from_xml` source retention and the schema-ordered serialization `to_xml` switches to.
- `docs/hld/10-bindings-spec.md`, lines 1808 to 1827, the Python story links paragraph with the F-X310 and F-X311 sentences.
- `docs/hld/14-development-backlog.md`, F-X312, lines 9359 to 9369.
- W3C XML 1.0 Fifth Edition, section 3.3.3 Attribute-Value Normalization and section 2.11 End-of-Line Handling, the reader rule the writer must respect.

## Approach

### Contract, decided under Q-S961-INT-13 and Q-S961-INT-14

Round-trip the exact target on every route, the user's answer to Q-S961-INT-13. No route gains a refusal. The fix lives in the format-neutral `oxml-opc` serializer, the user's answer to Q-S961-INT-14. Every relationship attribute value that `Relationships::to_xml` regenerates writes a tab as `&#9;`, a line feed as `&#10;` and a carriage return as `&#13;`, so a CRLF becomes `&#13;&#10;`. Reading keeps XML 1.0 normalization: a character reference reads as its character, and a literal tab, line feed or carriage return reads as a space. An unchanged relationship part keeps its source bytes, including a hexadecimal reference such as `&#x9;`. A regenerated part writes the decimal form. A space stays a literal space.

### The change

One private helper and the four attribute writes in `to_xml`, in `crates/oxml-opc/src/relationship.rs`:

```rust
/// Escapes one relationship attribute value. Tab, line feed and carriage
/// return become character references, because attribute value
/// normalization on read turns each literal one into a space.
fn escape_relationship_value(value: &str) -> String {
    quick_xml::escape::escape(value)
        .replace('\t', "&#9;")
        .replace('\n', "&#10;")
        .replace('\r', "&#13;")
}
```

`to_xml` (`:575-584`) keeps its element and attribute order, `Id`, `Type`, `Target`, then `TargetMode` when present, and pushes each value pre-escaped through quick-xml's raw tuple, which copies bytes unchanged (`src/events/attributes.rs:416-435`):

```rust
for rel in &self.items {
    let mut elem = BytesStart::new("Relationship");
    elem.push_attribute((b"Id".as_slice(), escape_relationship_value(&rel.id).as_bytes()));
    elem.push_attribute((b"Type".as_slice(), escape_relationship_value(&rel.rel_type).as_bytes()));
    elem.push_attribute((b"Target".as_slice(), escape_relationship_value(&rel.target).as_bytes()));
    if let Some(ref mode) = rel.target_mode {
        elem.push_attribute((b"TargetMode".as_slice(), escape_relationship_value(mode).as_bytes()));
    }
    writer.write_event(Event::Empty(elem))?;
}
```

`push_attribute` copies the bytes into the start tag before the temporary `String` drops. The root `xmlns` push (`:569-572`) is a constant and stays. The source-preserving early return (`:555-558`) stays first, so an unchanged part is byte-identical. The shape matches the existing `escape(..).replace(..)` precedent in `rpptx-oxml`. No new dependency: `oxml-opc` already depends on `quick-xml` and must not gain `oxml-core` for this.

All four attributes share the helper because it is one serializer rule for one attribute grammar. `TargetMode` is `External` or `Internal` in practice and `Id` is allocated, so only `Target` and an opaque `Type` can hold these characters in practice. Applying the rule to `Target` alone would leave a reader of `to_xml` to ask why one attribute differs.

### Unchanged

- Every reader, including XML 1.0 normalization of a literal character to a space.
- `rebind_for_import` and `merge_for_import` (rpptx only), which refuse control characters in `Type` and `Target` before any splice and refuse any result that does not reread equal. Their splice escape at `:364` and `:377` and their added-record writes at `:419-424` cannot receive a tab, LF or CR in `Type` or `Target`.
- No rdocx facade, binding, stub, error mapping or refusal order changes. "authored hyperlink relationship was lost" (`document.rs:35972`) stays as a defensive check. It is no longer reachable with whitespace.
- HTML drops a whitespace `href`, Markdown percent-encodes, mail merge refuses whitespace, rpptx setters refuse control characters. Each is correct today and keeps its behaviour.
- The signature canonical writer.

### Semver and release family (pass 1 S2)

No public item is added or changed. The output of the public `oxml_opc::relationship::Relationships::to_xml` changes, which is a behaviour change of a published API, compatible because it changes bytes only for a value holding a tab, line feed or carriage return, which no reader could read back before. `oxml-opc` is 0.15.0 with `publish = true` (`crates/oxml-opc/Cargo.toml:5`, `:12`). `rdocx-opc` re-exports it (`crates/rdocx-opc/src/lib.rs:3`). `rdocx`, `rpptx`, `rdocx-py`, the WASM and CLI crates change no source.

Release-family consequence, recorded and not decided here:
- `oxml-opc` ships only in the `rpptx-vX.Y.Z` family (`.claude/commands/release.md:18-21`). The `vX.Y.Z` family is exactly seven other crates (`:15-17`).
- crates.io users of `rdocx` and `rdocx-opc` get the fix only once an `rpptx` family release publishes the new `oxml-opc`. A `v*` release alone leaves their resolver on the registry `oxml-opc` 0.15.0.
- The PyPI `rdocx` wheel builds `oxml-opc` from source, so it gets the fix with the `vX.Y.Z` family release.
- Obligation for whoever prepares the release (`/release-notes` and `/release`): the notes must state this split, and publication must either include an `rpptx` family release carrying the new `oxml-opc` or say that Rust registry users of `rdocx` keep the old behaviour until one ships. This plan selects no version, tag or publication.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Exact round trip of a relationship value holding tab, LF or CR | `Relationships::to_xml` and every package save through `OpcPackage` (`package.rs:999-1015`, `:1357-1363`) and Flat OPC (`flat_opc.rs:455-470`) | `escape_relationship_value` in `to_xml`, the only regenerating writer of Word relationship parts | Model, `to_xml` bytes, `from_xml` reread, unchanged-source bytes |
| Word Native external hyperlink writers | `add_hyperlink_relationship`, `try_add_hyperlink_relationship`, `append_hyperlink`, `try_append_hyperlink`, `add_hyperlink_relationship_to_story`, `add_hyperlink_to_story`, `set_hyperlink_url` | Same provider, no caller change | Return value, live reader, `to_bytes`, reopen, Flat OPC round trip |
| Word Python writers | `Paragraph.add_hyperlink` on body, block control, cell, Related, header, footer, footnote, endnote, comment, `Document.add_hyperlink_to_story`, `Document.set_hyperlink_url` (in place, shared and anchor) | Same provider through the Native writers, no binding change | Call result, live `Hyperlink.url`, saved Target bytes, reread |
| Preservation of opened targets on regeneration | Opened `.docx` with `&#9;`, `&#10;`, `&#13;` or `&#x9;` targets, then a body append, a header story append or `insert_document` | Same provider. Unchanged parts keep their source | Read, unchanged save bytes, regeneration, reread |
| rpptx shared writer | Opened `.pptx` with an `&#9;` slide target, then a click edit that regenerates the slide relationships | Same provider. rpptx setters keep refusing control characters | Read, regeneration, reopen |
| Unchanged and excluded | Readers, HTML (drops), Markdown (percent-encodes), mail merge (refuses), rpptx setters (refuse), `rebind_for_import` (refuses), signature transform (already escapes) | Their own admission or writer | Inventory and the control legs only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `Relationships::to_xml` regeneration | `a\tb` writes `a&#9;b`, `a\nb` `a&#10;b`, `a\rb` `a&#13;b`, `a\r\nb` `a&#13;&#10;b`, `a\t\tb` `a&#9;&#9;b`, `\tab\t` `&#9;ab&#9;`, a `Type` `urn:a\tb` `urn:a&#9;b`. `from_xml` of the output yields equal items | `relationship.rs:575-584`, quick-xml 0.41.0 `escape.rs:115-117`, `:742-829` | A1 |
| `to_xml` without the three characters | Bytes identical to the predecessor, including `&amp;`, `&lt;`, `&gt;`, `&quot;`, `&apos;` and literal spaces | Same | A3 |
| `to_xml` of an unchanged opened part | Source bytes, including `&#x9;` and `&#10;` | `relationship.rs:555-558`, HLD 04:603-608 | A2, A3 |
| Readers | Literal tab, LF, CR read as one space each, literal CRLF as one space, decimal and hex references read as the character | XML 1.0 section 3.3.3, `relationship.rs:1101-1103`, expat (`logs/oracle-normalization.json`) | A3 |
| Native Word writers | Each returns, live and reopened URL equal the input. `add_hyperlink_relationship_to_story` returns `Ok(id)` | `document.rs:35882-35975`, `:38970-39095`, `:43126-43195` | A4, A5 |
| Opened Word targets on regeneration | The pre-existing exact target survives a body append, a header story append, `insert_document` and a Flat OPC round trip | Same | A6, A11 |
| Python routes | Every `Paragraph.add_hyperlink` placement returns a `Run`, every story and set route returns, live and reread `Hyperlink.url` equal the input, the saved Target holds the decimal references | Inventory | A8 to A10 |
| rpptx opened deck | The pre-existing exact target survives a slide run click edit and reopen | `crates/rpptx/src/lib.rs:13938-13966`, `set_run_click` `:14085`, `:14184`, `:14242` | A7 |
| Compatibility | Same Target bytes as python-docx 1.2.0 on lxml 6.1.3 for the four samples | `logs/python-docx-oracle.json` | Recorded fact, no runtime oracle |

## Dependency readiness

The backlog declares `**Depends on**: F-X311` (`docs/hld/14-development-backlog.md:9363`). F-X311 is integrated at a9214f07 and recorded `done` at 49753f76 (`docs/sprints/CURRENT_SPRINT.md:51`, `docs/sprints/BACKLOG.md:893`), "complete approved local provider checkpoint", whose provider gate names F-X312 and F-X313. This plan relies on F-X311's integrated source only for line pins, the Native checked writers it adds (`document.rs:43136`, `:43184`) and the Python test helpers it adds (`crates/rdocx-py/tests/test_core.py:14814-14908`). F-X312 changes none of F-X311's code, and F-X311's tests stay green because none asserts a spaced reread. The provider dependency is therefore met. Claim still requires this plan's approval. F-X313 (`docs/hld/14-development-backlog.md:9371`) also depends on F-X311 and edits the Python staging path, not the relationship writer. The two touch `test_core.py` and the `document.rs` test module in different places, so they are textually independent. Neither moves the hash harness baseline. F-X314 (`docs/hld/14-development-backlog.md:9383` at 972180c0, Q-S961-INT-15) declares `**Depends on**: F-X312`. It owns Word part attribute values such as `w:tooltip`, which this plan does not change, and it may reuse the decimal reference policy this plan fixes for relationship values. F-X312 depends on nothing in F-X314. F-X315 (`:9395`) is unrelated to this writer.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `Relationships::new()`, `add_external(HYPERLINK, sample)` for each `FX312_WHITESPACE` sample, plus one item with `Type` `urn:a\tb` | `to_xml` holds each written form from the contract table as an exact `Target="..."` or `Type="..."` substring, and `Relationships::from_xml(&xml).items` equals the input items | `oxml-opc` | `whitespace_relationship_values_round_trip_as_character_references` in `crates/oxml-opc/src/relationship.rs` `mod tests`, after `unchanged_relationship_parts_serialize_byte_for_byte` (`:1609`). Predecessor RED: substring missing and items differ (`a b`). GREEN fixed | none |
| A2 | Same test. `from_xml` of a part with `Target="https://example.com/a&#x9;b"` and `Target="https://example.com/c&#10;d"`. Then `add_external(HYPERLINK, "https://example.com/ok")` | Before the edit `to_xml` equals the source bytes. After it, `from_xml(to_xml)` yields the two old targets exact and the new one, and the output holds `a&#9;b` and `c&#10;d` | `oxml-opc` | Same test. Predecessor RED at the post-edit reread, GREEN fixed | none |
| A3 | `relationship_value_escaping_and_reader_normalization_are_otherwise_unchanged` in the same module. A set with `Target` `https://example.com/a b?x=1&y=<2>"'` and an internal target. Then `Relationships::from_xml`, which reads through `parse_relationship`, of parts whose `Target` holds literal `a<TAB>b`, `a<LF>b`, `a<CR>b`, `a<CR><LF>b` (the literal-read legs) and `&#9;`, `&#x9;`, `&#13;&#10;` (the reference legs) | `to_xml` bytes equal a literal pinned in the test, captured from the predecessor run and recorded in the progress file. Each literal reads `a b`, each reference reads its characters | `oxml-opc` | Predecessor control, GREEN on both. The byte pin discriminates W4, and the literal-read legs discriminate W5 | none |
| A4 | `hyperlink_targets_keep_tab_line_feed_and_carriage_return_on_every_writer` in `crates/rdocx/src/document.rs` `mod tests`, after `checked_append_hyperlink_refuses_non_xml_text_and_url_before_change` (`:86916`). For each `FX312_WHITESPACE` sample on fresh twins: `add_hyperlink_relationship`, `try_add_hyperlink_relationship`, `append_hyperlink`, `try_append_hyperlink`. Flat OPC leg: for each sample, the `add_hyperlink_relationship` document's `to_flat_opc_bytes()` (`flat_opc.rs:84`), whose embedded `/word/_rels/document.xml.rels` comes from `to_xml` through `copy_xml_without_declaration` (`:538-553`), then `Document::from_flat_opc_bytes` (`:45`) | `Document::from_bytes(to_bytes)` gives `hyperlink_url(&id)` or the `links()` URL equal to the sample. The Flat OPC bytes hold the sample's decimal written form inside the embedded relationship part, and the Flat OPC reread gives `hyperlink_url(&id)` equal to the sample | Native | Predecessor RED (`a b` in both legs, and the written form absent from the Flat OPC bytes), GREEN fixed. Uses only API present at a9214f07, so it compiles on the predecessor | none |
| A5 | Same test. A `set_header` document, header `StoryId` found as in `infallible_hyperlink_writers_and_story_writers_keep_their_url_contract` (`:86718`), refreshed after each edit. `add_hyperlink_relationship_to_story(&header, sample)`, `add_hyperlink_to_story(&header, "link", sample)`, and `set_hyperlink_url` on a header link from `add_hyperlink_to_story(.., "https://example.com/old")` and on a body link from `append_hyperlink` | The first returns `Ok(id)` and `hyperlink_url_for_story(&header, &id)` is exact live and after reopen. The others give an exact URL from `story_links` live and after reopen | Native | Predecessor RED: `Err` "authored hyperlink relationship was lost", then spaced URLs. GREEN fixed | none |
| A6 | Same test. A `Document::new()` with one body link and a header link, whose main and header relationship sets are replaced by `Relationships::from_xml` of their own bytes with the target spelled `a&#9;b`, written with `OpcPackage::write_to` (the source path keeps the reference on both sources) and reopened. Then `append_hyperlink("more", ok)`, and on a second copy `add_hyperlink_to_story(&header, "more", ok)` | The reopened copy reads `a\tb`. After each edit and a reopen, the old target is still `a\tb` | Native | Predecessor RED (`a b`), GREEN fixed | none |
| A7 | `opened_whitespace_hyperlink_targets_survive_slide_relationship_regeneration` in `crates/rpptx/tests/integration.rs`, after `shape_click_hyperlinks_reuse_relationships_and_survive_reopen` (`:17934`). `two_run_text_box()`, `set_shape_hyperlink(0, id, Some("https://example.com/seed"))`, then the slide relationship part replaced through `open_opc` (`:22781`) by `from_xml` of its bytes with the seed spelled `https://example.com/a&#9;b`, written and reopened. Then (a) `to_bytes` without edits, and (b) `set_run_hyperlink(0, id, 0, 1, Some("https://example.com/ok"))`, `to_bytes` and `Presentation::from_bytes` | The reopened deck reads `shape_hyperlink_address(0, id).unwrap() == Some("https://example.com/a\tb")`. (a) keeps the slide relationship part bytes equal to the rewritten source, GREEN on both. After (b), `shape_hyperlink_address(0, id)` is still exact, `slide_hyperlink_targets` (`:17920`) lists the old target exact and the new one, and `validate()` is empty | rpptx | `cargo test -p rpptx --test integration opened_whitespace_hyperlink`. Predecessor RED in (b) by source (`a b`: `set_run_hyperlink` reaches `set_run_click` (`lib.rs:14085`), which adds through `add_external` at `:14184` and installs the set with `set_part_rels` at `:14242`, and the save regenerates the slide relationships with `to_xml`). The implementer records the actual predecessor failure. If the predecessor refuses to open the rewritten deck, the row stops for an INT revision rather than being weakened | none |
| A8 | Python leg `ws_body`: `_fx310_body_paragraph("direct")` and `("block_control")`, each `_FX312_WHITESPACE_URLS` sample | `add_hyperlink("link", url)` returns a run reading `"link"`. Live and reread `hyperlinks[-1].url == url`. `_package_part_bytes(document, "word/_rels/document.xml.rels")` holds the decimal written form | Python installed | `test_external_hyperlink_url_whitespace_round_trips_on_every_route` in `crates/rdocx-py/tests/test_core.py`, after the F-X311 test (`:14910`, before `_fx268_body_work` at `:15030`). Predecessor RED (reread spaced), GREEN fixed | Final installed Python suite |
| A9 | Leg `ws_routes`: `add_hyperlink("link", url)` on a fresh cell, `_fx286_related_p1` first cell, header, footer, footnote, endnote and comment paragraphs (the `_fx311_route_paragraph` shapes plus footer and endnote) | Returns a run. Live and reread URL exact for the new link | Python installed | Predecessor RED: cell spaced, the rest `RdocxError` "authored hyperlink relationship was lost". GREEN fixed | Same |
| A10 | Leg `ws_story`: `add_hyperlink_to_story` on body, header, footer, footnote, endnote and comment stories. Leg `ws_set`: `set_hyperlink_url` on `_fx311_linked("body")`, `("header")`, `("anchor")`, a cell link, a comment link and `_linked_report_docx()` (`:1688`, shared relationship) | Each returns. Live and reread URL of the edited link exact. The shared case keeps the other link's target | Python installed | Predecessor RED (live spaced), GREEN fixed | Same |
| A11 | Leg `ws_opened`: a body link and a header link to `https://example.com/seed`, rewritten with `_rewrite_package` (`:4610`) to `&#9;`, `&#10;`, `&#13;` and `&#x9;` forms. Then (a) `to_bytes` without edits, (b) a body `add_hyperlink("more", ok)`, (c) a header `add_hyperlink_to_story(header, "more", ok)`, (d) `insert_document(source, at=1)` into a fresh document | (a) the rewritten relationship part bytes are equal, GREEN on both. (b), (c) and (d) keep the old target exact live and after reread | Python installed | Predecessor RED in (b), (c), (d), GREEN fixed | Same |
| A12 | Leg `ws_controls`: an opened literal tab target, the HTML and Markdown importer inputs of the inventory, and the URL `https://example.com/a b` on the body route | Literal tab reads `a b` and stays `a b` after a body append. HTML drops with one diagnostic, Markdown stores `%09`. The space URL is saved as `Target="https://example.com/a b"` with no `&#32;` | Python installed | Predecessor control, GREEN on both | Same |
| A13 | Rerun `scripts/run_whitespace_inventory.py` on the fixed wheel. Rerun F-X311's `/private/tmp/s961-f311-impl-1/scripts/digests.py` and `/private/tmp/s961-f311-design-1/scripts/run_url_inventory.py` and `run_import_inventory.py` | Whitespace inventory: every tab, LF, CR, CRLF, two-tab and edge-tab row becomes returned, live exact, reread exact, saved decimal references. Space, importer, literal-tab and tooltip rows equal, the tooltip row being F-X314 scope. F-X311 digests, compared with `/private/tmp/s961-f311-impl-1/logs/digests-fixed-1.json`: exactly the six `document_rels_sha256` values for `a\tb`, `a\nb`, `a\rb` at `direct` and `block_control` change, with exact `reread_urls`. Every `document_xml_sha256` and the other ten rows equal. F-X311 URL inventory, compared with `/private/tmp/s961-f311-impl-1/logs/url-inventory-fixed.json`: exactly the six `valid` rows `body_direct_fresh` and `header` with `a\tb`, `a\nb`, `a\rb` change, to `Run` with an exact reread. The import inventory, compared with `/private/tmp/s961-f311-impl-1/logs/import-inventory-fixed.json`, is equal | Python installed | Recorded diagnostic in the progress file | none |
| A14 | Existing controls at a9214f07 (Test plan) | Unchanged on predecessor and fixed | All | Named in Test plan | Final gate |

Semantic predecessor RED for the story: A1, A2, A4 to A11 fail on the predecessor through existing public API and pass on the fixed source. A3 and A12 are predecessor controls that pin what must not move. Backlog promises: the inventory of every writer and reader (inventory section, A13), where the characters are normalized (Problem), round trip on every route or consistent refusal (Q-S961-INT-13, A1 to A11), routes that already behave correctly keep their behaviour (A12, A14), predecessor RED and fixed GREEN (Test plan), independent review and its own labelled commit (checklist), any hash delta declared (Hash harness).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Tab, LF, CR, CRLF, repeated tab, leading and trailing tab | Exact round trip, decimal references | W1 tab only, W3 a CRLF written as one `&#10;` |
| C2 | `Target` and an opaque `Type` | Both escaped | W2 `Target` only |
| C3 | Values with `& < > " '` and spaces, no whitespace controls | Predecessor bytes | W4 over-escaping such as `&#32;` for a space |
| C4 | Literal whitespace and references on read | Literal reads a space, reference reads its character | W5 a reader that stops normalizing, beside the fixed writer |
| C5 | Unchanged opened part, then a regenerating edit | Source bytes first, exact values after | W6 a writer that always regenerates, breaking `unchanged_relationship_parts_serialize_byte_for_byte` and A2's verbatim check |
| C6 | Body, cell, Related, header, footer, notes, comment, `add_hyperlink_to_story`, `set_hyperlink_url` in place, shared and anchor, Flat OPC | Exact live and reread on every route | A route-local workaround, such as relaxing the "lost" match to compare with spaces, which keeps the stored target wrong |
| C7 | Opened Word and PowerPoint targets with decimal and hex references, then regeneration and copy | Preserved | A Word-only fix in rdocx that leaves the shared writer, and so rpptx and `insert_document`, losing them |
| C8 | HTML, Markdown, literal tab, space | Unchanged | An implementation that newly percent-encodes, refuses or rewrites these |

Omitted axes: `TargetMode` and `Id` share the helper with `Type` and `Target`, and no writer authors whitespace in them. Two-level block control paragraphs refuse by route before any URL handling (F-X311 A3). Internal `#anchor` links write no relationship. rpptx table cell links share `set_run_click` with text-box runs. `oxml-sml` and `oxml-chart` share the serializer and author no such value. WASM and CLI expose no hyperlink writer.

## Rejected alternatives

- Refusing tab, LF and CR on every route. They are legal XML, python-docx round-trips them, and the fix is a few lines in the shared writer. Refusal would add an error class to routes that return today: body and cell `Paragraph.add_hyperlink`, `add_hyperlink_to_story`, `set_hyperlink_url`, `insert_document` and the Native main-part writers.
- Fixing the reader (no attribute value normalization). It would misread every producer file that writes a literal tab or line break in a relationship attribute, against XML 1.0.
- A Word-only fix in rdocx, for example re-escaping in the facade or relaxing the exact-target match at `document.rs:35972`. The bytes come from the shared serializer, so the target would still be stored wrong, and opened documents, imports, comparison, Flat OPC and rpptx would keep losing it.
- Escaping only `Target`. Same serializer rule for one attribute grammar, and a per-attribute exception is a case a reader must consider.
- Hexadecimal references. Semantically equal, but the workspace writers and python-docx use decimal.
- A shared escape helper in `oxml-core`. `oxml-opc` does not depend on `oxml-core`, and adding a crate edge for three `replace` calls is not justified.
- Changing `rebind_for_import`. It already refuses control characters in `Type` and `Target`, so it refuses consistently, and it is rpptx-only.
- Fixing `w:tooltip` and other part attributes here. Out of the relationship target scope. The user routed it under Q-S961-INT-15 to F-X314, which depends on this story.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | Predecessor export of the claim Base with only the new tests added: `cargo test -p oxml-opc --lib relationship_value`, `cargo test -p rdocx --lib hyperlink_targets_keep`, `cargo test -p rpptx --test integration opened_whitespace_hyperlink`, each tree with its own `CARGO_TARGET_DIR` | RED: A1, A2, A4 to A7 fail with the spaced value or the "lost" error. GREEN: A3. The A3 byte literal is captured from this run |
| local scoped | regression | Same three commands on the fixed source in a new target | GREEN on every test |
| local scoped | regression | New parametrized `test_external_hyperlink_url_whitespace_round_trips_on_every_route` in `crates/rdocx-py/tests/test_core.py`, legs `ws_body`, `ws_routes`, `ws_story`, `ws_set`, `ws_opened`, `ws_controls`, reusing `_fx310_body_paragraph`, `_fx311_route_paragraph`, `_fx311_story`, `_fx311_linked`, `_fx286_related_p1`, `_linked_report_docx`, `_rewrite_package` and `_package_part_bytes`. Run on the predecessor wheel, which may be the existing 3344584e wheel when `git diff --stat a9214f07 <claim Base> -- crates Cargo.lock Cargo.toml` is empty, otherwise a fresh build in its own target, hash recorded | RED: `ws_body`, `ws_routes`, `ws_story`, `ws_set`, `ws_opened`. GREEN: `ws_controls` |
| local scoped | regression | Same test on a fresh wheel from the fixed source in a new target | GREEN on every leg |
| local scoped | regression | Native mutants W1 to W6 as defined below, each its own export of the fixed source and its own `CARGO_TARGET_DIR`, `cargo test -p oxml-opc --lib relationship`, diff and sha256 recorded | W1 RED in A1 (LF, CR and CRLF samples). W2 RED in A1 (the `Type` sample). W3 RED in A1 (the CRLF sample). W4 RED in A3 (bytes). W5 RED only in A3, in its literal-read legs, with A3's byte pin, A1 and A2 passing. W6 RED in A2 (unchanged source) and in `unchanged_relationship_parts_serialize_byte_for_byte`. Every other `oxml-opc` relationship test passes on each mutant |
| local scoped | regression | Existing controls at a9214f07: `oxml-opc` `round_trip_relationships` (`relationship.rs:1491`), `encoded_relationship_values_are_decoded_before_validation_and_escape_once` (`:1587`), `unchanged_relationship_parts_serialize_byte_for_byte` (`:1609`), the `fx216_*` relationship tests (`:1628-2059`), `cargo test -p oxml-opc --lib signature`. `rdocx` `append_hyperlink_round_trips` (`document.rs:86671`) and the three F-X311 tests (`:86718`, `:86861`, `:86916`), `cargo test -p rdocx --test integration_test author_mail_merge_mappings_use_word_slots` (`integration_test.rs:36243`) for the mail merge attribute escapes. Python `test_body_external_hyperlink_url_refuses_non_xml_characters` (`test_core.py:14910`, all seven legs), `test_hyperlinks_are_added_to_paragraphs_and_stories`, `test_hyperlinks_are_retargeted_or_removed_in_every_story`. `rpptx` `shape_click_hyperlinks_reuse_relationships_and_survive_reopen` (`integration.rs:17934`) and `run_hyperlinks_reuse_resolve_and_prune_their_relationships` (`:18081`) | Unchanged on predecessor and fixed |
| local scoped | regression | A13 reruns on the fixed wheel | Only the stated rows change |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo check -p oxml-opc -p rdocx -p rpptx --all-targets`, strict clippy on those, `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | `/verify --full`: workspace tests with `--exclude rdocx-py --exclude rpptx-py`, the complete installed Python suite, the hash harness, WASM check (`rdocx-wasm` and `rpptx-wasm` link `oxml-opc`) | Pass, harness unchanged |

Test gate: regression.

Mutants, each a single edit to the fixed source:
- W1: `escape_relationship_value` replaces only `'\t'`.
- W2: only the `Target` push uses `escape_relationship_value`, and `Id`, `Type` and `TargetMode` keep `push_attribute((&str, &str))`.
- W3: the helper first replaces `"\r\n"` with `"\n"`, so a CRLF is written as `&#10;`.
- W4: the helper also replaces `' '` with `"&#32;"`.
- W5: the fixed writer is kept and only the reader changes. In `parse_relationship` (`relationship.rs:1101-1103`) the value is read without attribute value normalization, so a character reference still decodes but a literal tab, line feed or carriage return is kept. This is the wrong implementation C4 describes (pass 1 S1). Revision 3 named `decode_and_unescape_value`, which quick-xml 0.41.0 deprecates and implements as `decoded_and_normalized_value_with` (`src/events/attributes.rs:340-349`), so that mutant changed nothing observable (pass 2 D1). The replacement uses `Decoder::decode` (`src/encoding.rs:123`, `Result<Cow<'b, str>, EncodingError>`) and `quick_xml::escape::unescape` (`src/escape.rs:222-224`, through `unescape_with` at `:265-317`, which replaces only `&...;` sequences and copies every other byte). `OpcError` converts from `quick_xml::Error` (`crates/oxml-opc/src/error.rs:14`), which converts from both error types (`src/errors.rs:250-264`):

  ```rust
  let value = quick_xml::escape::unescape(
      &decoder
          .decode(&attribute.value)
          .map_err(quick_xml::Error::from)?,
  )
  .map_err(quick_xml::Error::from)?
  .into_owned();
  ```
- W6: the source-preserving early return in `to_xml` (`relationship.rs:555-558`) is removed.

W4 and W5 pass A1 and A2: W4 writes a reference that still reads as a space, and under W5 every reference still decodes to its character. That is why A3 exists. W5 fails only in A3's literal-read legs, because no other `oxml-opc` relationship test holds a literal tab, LF or CR inside a relationship attribute value (a search of `crates/oxml-opc/src` at 49753f76 finds none). Python, rdocx and rpptx tests are not rerun per mutant, because each mutant lives in the one shared function those tests reach and the predecessor RED already discriminates them.

Sample constants, written as ASCII escapes in both languages. `_FX312_WHITESPACE_URLS` and `FX312_WHITESPACE` pair each URL with its written Target form: `https://example.com/a\tb` with `https://example.com/a&#9;b`, `...a\nb` with `...a&#10;b`, `...a\rb` with `...a&#13;b`, `...a\r\nb` with `...a&#13;&#10;b`, `...a\t\tb` with `...a&#9;&#9;b`, and `\thttps://example.com/ab\t` with `&#9;https://example.com/ab&#9;`. Rust spells them `\t`, `\n` and `\r`.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the paragraph at lines 603 to 608, after "after a graph mutation.": "Schema-ordered serialization writes a tab, line feed or carriage return in any relationship attribute value as `&#9;`, `&#10;` or `&#13;`, because XML attribute value normalization on read turns a literal one into a space. Reading keeps that normalization, so a reference reads as its character and a literal one reads as a space. An external target holding them therefore round-trips exactly in OPC and Flat OPC packages."
- `docs/hld/10-bindings-spec.md`, the story links paragraph, after "publication with `PackageError` naming the relationship part, line and column." (a9214f07:1827): "An external `url` holding a tab, line feed or carriage return is legal and is stored and reread exactly on every route, body, table cell, related story, `Document.add_hyperlink_to_story` and `Document.set_hyperlink_url`, through the shared relationship writer HLD 04 describes."
- `docs/hld/14-development-backlog.md`, the F-X312 entry at lines 9359 to 9369, appended to its last paragraph: "Under Q-S961-INT-13 and Q-S961-INT-14 the approved contract round-trips the exact target on every route. `oxml_opc::relationship::Relationships::to_xml` writes tab, line feed and carriage return as character references, readers keep XML attribute value normalization, and no route gains a refusal." The matching `BACKLOG.md` and `CURRENT_SPRINT.md` rows are tracker metadata the INT records.

## Risk routing

- **Any parser or serialiser** (`docs/hld/04-opc-and-packaging.md`, `docs/hld/06-presentationml-model.md`): `xsd:sequence` order is untouched, because only attribute value bytes change and the `Relationship` attribute order stays `Id`, `Type`, `Target`, `TargetMode`. Prefix-tolerant read and fixed-prefix write are untouched (`to_xml` writes the default namespace). Relationship parts do not use `capture_element`. Their verbatim preservation is the `source` early return, proven byte for byte by `unchanged_relationship_parts_serialize_byte_for_byte`, A2's unchanged-source check and A11 (a), and the opaque-row splice tests `fx216_relationship_*` stay green. HLD 06 has no relationship serializer text to change. rpptx is covered by A7.
- **Shared semantic behavior with multiple consumers** (`.claude/skills/differential-testing.md`): the consumer map and the same whitespace samples compared across the `oxml-opc` writer, seven Native Word writers, every Python route, opened Word documents and an opened deck, at live read, save, reopen, import copy and Flat OPC (A1 to A13).
- **Compatibility** (`.claude/commands/design.md`, Design validation): the primary sources are pinned, XML 1.0 section 3.3.3, quick-xml 0.41.0 `escape.rs`, and python-docx 1.2.0 on lxml 6.1.3 as a recorded fact. No runtime oracle comparison is claimed, and no Word or LibreOffice acceptance is claimed.
- **Grammar, scope, compatibility mode or empty collection**: one and many whitespace characters, leading and trailing, CRLF, literal versus reference, decimal versus hex, unchanged versus regenerated parts (C1 to C5).
- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`, `CLAUDE.md` structural rules, pass 1 S2): the published `Relationships::to_xml` changes its output for these values. The semver statement and the release-family consequence are in Approach, Semver and release family. The final gate is `/verify --full` step 10, the patched `cargo publish --workspace --dry-run` and the `.crate` size assertion, which this story does not otherwise affect. No surface is added. The release-notes and publication obligation passes to `/release-notes` and `/release`.
- Not triggered: no binding or stub change, no new crate edge, trait, generic, module, file or flag.

## Hash harness

Unchanged. `scripts/hash_harness.py` hashes only `word/document.xml`, `word/styles.xml` and `word/numbering.xml` (`:42-46`), the PNG and three PDF entries of seven samples from `crates/rdocx/examples/generate_all_samples.rs`, which authors no external link and no relationship value holding a tab, line feed or carriage return (its tabs are paragraph text at `:351-366`). The harness does not hash relationship parts, so it gives no evidence for this story either way. The byte evidence is A3 (predecessor bytes for values without the three characters), A11 (a) (unchanged opened parts) and the declared A13 delta: the six F-X311 A2 relationship digests for `a\tb`, `a\nb` and `a\rb`, which change because their rereads become exact. No other output byte is expected to change in any format.

Declared deltas to recorded F-X311 evidence, each a rerun the implementer records (A13):
- F-X311 A2 digests (`/private/tmp/s961-f311-impl-1/logs/digests-fixed-1.json` and `digests-fixed-2.json`, the source of `RUNS.json` `A2_digests`): exactly six `document_rels_sha256` values change, `direct` and `block_control` for `https://example.com/a\tb`, `a\nb` and `a\rb`, and their `reread_urls` become the exact URL. All sixteen `document_xml_sha256` values and the other ten rows are equal. F-X311's `A2_summary` (`base_equals_fixed`) remains a statement about the F-X311 predecessor and fixed wheels and is not reopened.
- F-X311 A12 URL inventory (`/private/tmp/s961-f311-impl-1/logs/url-inventory-fixed.json`): exactly the six `valid` rows `body_direct_fresh` and `header` with `https://e.com/a\tb`, `a\nb` and `a\rb` change. The body rows keep `Run` and reread exact. The header rows change from `RdocxError` "authored hyperlink relationship was lost" with unchanged bytes to `Run` with an exact reread. Every other row, and the import inventory, is equal.
- F-X311 tests in the tree stay green: `test_body_external_hyperlink_url_refuses_non_xml_characters` leg `url_valid` (`test_core.py:14938-14948`) asserts only twin equality and the reread text, and the Native `checked_*` tests compare checked and infallible twins (`document.rs:86882-86895`). The A9 printed digests use `https://example.com/ok` and are unchanged.

## Implementation checklist

- [x] Recheck that the claim Base is at or after 49753f76 and the pins above still hold
- [x] Predecessor RED: the three Native test commands on a predecessor export, and the Python test on the predecessor wheel, with the A3 literal captured and the wheel hash recorded
- [x] Add `escape_relationship_value` and use it for the four attributes in `Relationships::to_xml`, `crates/oxml-opc/src/relationship.rs`
- [x] Add the two `oxml-opc` tests, the `rdocx` test, the `rpptx` test and the Python test, all samples as ASCII escapes
- [x] GREEN on the fixed source and a fresh fixed wheel, then mutants W1 to W6, each in its own export and target
- [x] Rerun the existing controls and the A13 diagnostics, record exits, counts and digests from the runs themselves
- [x] HLD 04, HLD 10 and the HLD 14 F-X312 sentence
- [x] Record the release-family obligation of Approach, Semver and release family in the progress file for `/release-notes` and `/release`
- [x] Labelled behaviour commit `F-X312, preserve tab, line feed and carriage return in relationship targets`, one commit, with `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every promised operation has an entry point and an A-ID: the shared writer (A1 to A3), the four main-part Native writers and Flat OPC (A4), the three story Native writers (A5), opened Word preservation (A6, A11), rpptx (A7), every Python route (A8 to A10), the unchanged routes (A12, A14) and the inventory (A13). No public signature, Python stub or binding changes, so no exposure decision is needed. No cached projection or performance budget is involved, and the helper is linear in the value length on the regeneration path only. Q-S961-INT-13 and Q-S961-INT-14 are answered and applied in Approach, HLD impact and the acceptance rows. Q-S961-INT-15 is answered as F-X314 and adds nothing to this scope. No question remains open. The plan stays a draft until independent review and INT approval.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-11 | F-X312 all | Tab, LF and CR in an external URL are carriable but not preserved | Answered by the user on 2026-11-12, relayed by the claude INT: a new S96.1 story, registered as F-X312 at bb20f40f |
| Q-S961-INT-13 | F-X312 A1 to A13, HLD 04, HLD 10, HLD 14 | Contract: (A) round-trip the exact target on every route through character references in the shared writer, or (B) refuse tab, LF and CR consistently before any change. Recommendation was A | Answered by the user on 2026-11-12, relayed by the claude INT: round-trip exactly (A) |
| Q-S961-INT-14 | F-X312 A1 to A3, A7, A13, HLD 04 | Scope: the fix lives in the format-neutral `oxml-opc` serializer, so it also changes rpptx, SpreadsheetML and chart package output, but only for a relationship value holding tab, LF or CR. rpptx setters keep refusing control characters. Recommendation was to accept | Answered by the user on 2026-11-12, relayed by the claude INT: accept the shared `oxml-opc` fix |
| Q-S961-INT-15 | none in F-X312 | Observation: `Paragraph.add_hyperlink(.., tooltip="a\tb")` writes a literal tab into `w:tooltip` in `word/document.xml` (`logs/whitespace-inventory-a9214f07.json`, `tooltip_tab`), which reads as a space. Not a relationship target | Answered by the user on 2026-11-12, relayed by the claude INT: registered separately as F-X314 at 972180c0 (`docs/hld/14-development-backlog.md:9383`), which depends on F-X312 and is outside F-X312 scope |

## Local provider checkpoint, 2026-11-12

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the formal consumer F-X314, under the run-sprint dependency-prefix route. It actually passed: predecessor RED and fixed GREEN for the oxml-opc, rdocx, rpptx and installed Python legs, mutants W1 to W6 caught where planned, the digital-signatures control on both trees, the declared F-X311 deltas re-observed exactly, strict lint, format and prose, and independent microscope passes 1 and 2 ending at 0 defects, 0 smells and 0 nitpicks. The local provider source is integrated at `9232dd83`, the squash of the reviewed worker commit `7c310c13`, and is an ancestor of the canonical Base F-X314 claims from. Every final sprint obligation stays pending, including the hash harness, the workspace and installed suites, WASM, docs, the patched publish dry run and the release-family note for oxml-opc. No AS_BUILT or SPRINT_TRACKER entry is written here.

