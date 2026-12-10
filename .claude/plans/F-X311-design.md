# F-X311, Refuse unsavable characters in hyperlink relationship targets

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

The user routed this defect to a new S96.1 story under Q-S961-INT-08 on 2026-11-12, registered at 43ecf281. Draft revision 2 records the user's answers of 2026-11-12, relayed by the claude INT: Q-S961-INT-09 chose option A, Q-S961-INT-10 adds `try_append_hyperlink`, and Q-S961-INT-11 is routed to the separate story F-X312. Draft revision 3 answers design contract pass 1 (`.claude/reviews/F-X311-design-contract-pass-1.md`, 1 defect, 1 smell, 4 nitpicks) by finding ID, and records one new observation as Q-S961-INT-12. Revision 2 is kept as `/private/tmp/s961-f311-design-1/F-X311-design.rev2.md`. Source facts are pinned to canonical `sprint/s96.1` at 41e04fb6. `git diff --stat 7059ba6e 41e04fb6` touches only `docs/hld/14-development-backlog.md` (the F-X312 and F-X313 entries after line 9357), the three tracker files and `.claude/plans/F-X298-design.md`, so every line cited below at 7059ba6e, which integrates F-X310, is identical at 41e04fb6. Product source outside `crates/rdocx-py/src/paragraph.rs`, `crates/rdocx-py/Cargo.toml`, `Cargo.lock` and `crates/rdocx-py/tests/test_core.py` is byte-identical to the registration commit 43ecf281 (an empty `git diff --stat 43ecf281 7059ba6e` over `crates/rdocx`, `crates/oxml-core`, `crates/oxml-opc`, `crates/rpptx`, `crates/rdocx-py/src/document.rs` and `crates/rdocx-py/src/lib.rs`), so the inventory below applies to 7059ba6e. The inventory was executed read-only on two installed wheels from `/private/tmp/s961-f310-impl-1`: the Base wheel (sha256 4513eff5, product source equal to 43ecf281) and the F-X310 revision 3 wheel (sha256 8b8834f8, whose `paragraph.rs` differs from 7059ba6e only in a two-line comment, `/private/tmp/s961-f310-impl-1/COMMENT_ONLY.diff`). Scripts and logs are under `/private/tmp/s961-f311-design-1`. Draft revision 4 applies the design contract pass 2 nitpicks (`.claude/reviews/F-X311-design-contract-pass-2.md`, 0 defects, 0 smells, 3 nitpicks) and records the answer to Q-S961-INT-12. Revision 3 is kept as `/private/tmp/s961-f311-design-1/F-X311-design.rev3.md`. Approved by the claude INT on 2026-11-12 after design contract passes 1 and 2 (0 defects, 0 smells), with the pass 2 nitpicks applied. Approval supplies no implementation or executed qualification.

## Problem

Python `Paragraph.add_hyperlink(text, url)` with an external `url` on a body paragraph, direct or one level inside a block content control, accepts a `url` holding a character XML 1.0 cannot carry, such as U+0001. The call returns a `Run`, and the next `to_bytes` raises `PackageError` "OPC package error: /word/_rels/document.xml.rels holds U+0001 at line 7, column 140, a character XML 1.0 cannot carry". The same holds on the F-X310 wheel, because F-X310 checks only the link text. The Native writers `Document::add_hyperlink_relationship` and `Document::append_hyperlink` accept the same URL and the save fails. HLD 04 requires a fallible free-text entry point to refuse earlier, naming the one-based character position.

Cause, from source at 7059ba6e:
- `PyParagraph::append_run` (`crates/rdocx-py/src/paragraph.rs:588-684`) stages the relationship before the candidate edit. Related routes call Native `add_hyperlink_relationship_to_story` (`:611`). Every other route calls Native `Document::add_hyperlink_relationship` (`:614`).
- `Document::add_hyperlink_relationship` (`crates/rdocx/src/document.rs:43153-43164`) returns a plain `String`. It calls the shared admission `add_external_relationship_checked` (`:32064-32087`), which reserves an id and pushes the target with no character check, then commits without serializing.
- On the Body route `append_run` reaches the F-X310 text check (`paragraph.rs:651-654`) and publishes through `prepare_word_revision` (`:655-656`) without serializing the relationship part, so the character first fails at save. On the Cell route the same unchecked relationship is staged, but the checked cell edit `edit_cell_paragraph` (`document.rs:38748`) refuses with the OPC message naming the relationship part, after the tooltip check of the edit (observed order) and before publication.
- Native `Document::append_hyperlink` (`document.rs:43123-43146`) returns `()` and calls the same admission with the same `.expect`. Nothing serializes, so by source it accepts and the save fails. Its `text` is unchecked too. It has no Python binding.

## Writer and route inventory

"Accept then fail" means the call returns and the next `to_bytes` raises `PackageError` naming the relationship part. "Refuses" means the call raises and `to_bytes` returns the unchanged bytes. Python rows were observed with `https://example.com/\x01` (`logs/url-inventory-base.json`). Every row is identical on the F-X310 wheel except the two order rows that also carry invalid text, noted below (`logs/url-inventory-fixed-r3.json`). The import rows are identical on both wheels (`logs/import-inventory-*.json`).

### Python writers

| Writer and placement | Native path reached | Outcome on Base and on the F-X310 wheel |
|---|---|---|
| `Paragraph.add_hyperlink(text, url)`, body direct (`Document()` plus `add_paragraph`) | `add_hyperlink_relationship` (`paragraph.rs:614`) | **Accept then fail**, `/word/_rels/document.xml.rels` |
| Same, body one level inside a block content control | Same | **Accept then fail**, same part |
| Same, body two levels inside block content controls | Route refusal at `ParagraphLocation::native` | Refuses, `RdocxError` "paragraph has no checked physical owner", also for a valid URL |
| Same, table cell (`add_table(1, 1)` and from XML) | `add_hyperlink_relationship`, then `edit_cell_paragraph` | Refuses, `PackageError` naming `/word/_rels/document.xml.rels`, line and column |
| Same, Related cell paragraph (`_fx286_related_p1`) | `add_hyperlink_relationship_to_story` (`paragraph.rs:611`) | Refuses, `PackageError`, `/word/_rels/document.xml.rels` |
| Same, header, footer, footer table cell | Same story path | Refuses, `PackageError`, `/word/_rels/header1.xml.rels` or `footer1.xml.rels` |
| Same, footnote, endnote, comment | Same story path | Refuses, `PackageError`, `/word/_rels/footnotes.xml.rels`, `endnotes.xml.rels` or `comments.xml.rels` |
| `Paragraph.add_hyperlink(text, "#...")`, every route | Native `add_internal_hyperlink_at` | Not an external target. `"#b\x01"` refuses with `XmlError` "internal hyperlink holds U+0001 at character 2" |
| `Document.add_hyperlink_to_story(story, text, url)` (`crates/rdocx-py/src/document.rs:16642-16660`), body, header, footer, footnote, endnote, comment | Native `add_hyperlink_to_story` (`document.rs:35882-35934`), which runs `prepare_staged_package` and `reopen_prepared_staged` (`:35916-35917`) | Refuses on every story, `PackageError` naming the story's relationship part |
| `Document.set_hyperlink_url(hyperlink, url)` (`crates/rdocx-py/src/document.rs:16546-16556`), body, cell, header, footer, footnote, endnote, comment (in-place retarget), python-docx shared relationship and `w:anchor` link (new relationship) | Native `set_hyperlink_url` (`document.rs:38970-38977`) through `edit_story_hyperlink`, in place at `:39045` or new at `:39054`, then `prepare_and_reopen_staged` (`:39093`) | Refuses on every case, `PackageError` naming the relationship part |
| `Document.from_html`, `Document.insert_html`, `href` holding U+FFFE or U+FFFF in the path, query or a `mailto:` | `safe_hyperlink` (`crates/rdocx/src/html.rs:2453-2469`) admits non-ASCII, then `add_hyperlink_relationship` (`:4144`) | Refuses, `PackageError` naming `/word/_rels/document.xml.rels`. `insert_html` leaves the bytes unchanged |
| Same, `href` holding a C0 control, literal or `&#1;` | `safe_hyperlink` refuses ASCII controls | Link dropped with the diagnostic "dropped HTML link target and retained anchor text". No failure |
| `Document.from_markdown`, a destination holding U+FFFF, `&#xFFFF;` or `&#1;` | Markdown percent-encodes the destination | Accepted and savable, for example `https://example.com/%EF%BF%BF` |
| `Document.from_markdown`, a literal C0 control in a destination or autolink | Not a link in Markdown, the character stays in the text | Refuses at construction, `PackageError` naming `/word/document.xml` |

No other Python writer takes an external hyperlink target. There is no `Run` or `Hyperlink` URL setter (`crates/rdocx-py/python/rdocx/_rdocx.pyi:504-523` declares `Hyperlink` properties read-only). `:1561-1562` and `:1637` are the only `url` parameters that write a target. `Hyperlink.__new__` (`:505-514`) also takes `url: str | None`, but it only builds a snapshot value that `set_hyperlink_url` and `remove_hyperlink` resolve against the document, and writes nothing (pass 1 N3).

### Native writers

| Native writer | Signature at 7059ba6e | Outcome |
|---|---|---|
| `Document::add_hyperlink_relationship` (`document.rs:43153`) | `(&mut self, url: &str) -> String` | **Accept then fail**. Observed through the Python body route, which reaches exactly this call |
| `Document::append_hyperlink` (`document.rs:43123`) | `(&mut self, text: &str, url: &str)` | **Accept then fail**, by source, for a bad `url` and for a bad `text`. No Python binding |
| `Document::add_hyperlink_relationship_to_story` (`document.rs:35937`) | `-> Result<String>` | Refuses, `Error::Opc` from `prepare_and_reopen_staged` (`:35959`). Observed through the Python Related and story-paragraph routes |
| `Document::add_hyperlink_to_story` (`document.rs:35882`) | `-> Result<()>` | Refuses, `Error::Opc`. Observed through Python |
| `Document::set_hyperlink_url` (`document.rs:38970`) | `-> Result<()>` | Refuses, `Error::Opc`. Observed through Python |
| `Document::from_html`, `Document::insert_html_fragment` (`document.rs:39146`) and the story HTML path `add_html_hyperlink_relationship_to_story` (`document.rs:32105-32117`, `pub(crate)`) | Fallible importers | Refuse, `Error::Opc`, as the Python rows show |
| Mail merge external source (`crates/rdocx/src/field.rs:20879`) | Fallible | Already refuses with `XmlError` label `"mail-merge external URI"` before any change |
| Fragment, document and rich mail merge imports that copy external relationships (`field.rs:6161`, `:6193`, `document.rs:32847`), and comparison, which carries edited hyperlink relationships (`comparison.rs:2078-2095`) | Internal | Copy targets that reader admission (HLD 04) or an earlier writer admitted. A bad target can reach them only from an opened package, which the reader refuses, or from an in-memory document built with the two unchecked writers in the first two rows, whose checked variants close it. Excluded, not a free-text entry point |
| `oxml_opc::Relationships::add_external` (`crates/oxml-opc/src/relationship.rs:718-727`) and the public `Relationship::target` field | Raw format-neutral model | Excluded. A raw model write is not a free-text entry point, and the OPC serializer refuses at save as HLD 04 states. Changing `oxml-opc` would change a format-neutral contract for rpptx too |
| rpptx `set_shape_hyperlink_at`, `set_run_hyperlink`, `set_cell_run_hyperlink` (`crates/rpptx/src/lib.rs:13722-13746`, `:13938-13963`, `:13973`) | Fallible | Excluded. rpptx shares no rdocx admission code and already refuses every `char::is_control` and U+FFFE or U+FFFF before change. Its importers (`crates/rpptx/src/html.rs:2562`, `pdf.rs:5042`) use the raw `add_external` and are not Word writers |

Only the bold rows accept and then fail: two Python placements and two Native writers. Every other writer keeps its class and message.

Both infallible Native writers also `.expect` the shared admission (`document.rs:43126-43129`, `:43156-43159`), which returns `Error::Other("relationship id range is exhausted")` when the owner already holds `rId4294967295` (`reserve_relationship_id_checked`, `:6392-6414`, and `ensure_relationship_capacity`, `:6502-6518`). That is reachable from an opened package. The probe `scripts/run_exhausted_probe.py` on the F-X310 wheel (`logs/exhausted-fixed-r3.json`) observed Python body `Paragraph.add_hyperlink` raising `PanicException` "an in-memory document can install a hyperlink relationship: Other(\"relationship id range is exhausted\")" with unchanged bytes, while `Document.add_hyperlink_to_story` raises `RdocxError` "relationship id range is exhausted". The Python panic is pre-existing and not a character defect. It is recorded as Q-S961-INT-12, routed to F-X313, and is not changed here.

### Error order inventory, body direct paragraph, bad URL `https://example.com/\x01`

- A stale paragraph raises `StaleElementError`. A stale `Hyperlink` snapshot raises `StaleElementError` from `set_hyperlink_url`.
- `anchor=` raises `NotImplementedError` naming `add_internal_hyperlink`.
- A tooltip `"\x02"` raises `XmlError` "hyperlink tooltip holds U+0002 at character 1", on the Body and Cell routes. On the header route the URL refusal (`PackageError`) comes first, because the story relationship is checked when it is staged.
- A two-level control paragraph raises `RdocxError` "paragraph has no checked physical owner".
- Invalid text `"\x01"` with a bad URL: accept then fail on Base. On the F-X310 wheel it raises `XmlError` "hyperlink text holds U+0001 at character 1". Cell, Related and header refuse with the relationship part message first.
- An empty URL `""` is accepted and saves. A URL holding a lone surrogate raises `UnicodeEncodeError` at argument conversion, before any rdocx code.
- Valid XML characters in a URL (tab, LF, CR, U+007F, U+0085, an astral character, U+FFFD) are accepted on the body route and save. Tab, LF and CR reread as a space, and on the header route they raise `RdocxError` "authored hyperlink relationship was lost" (`document.rs:35972`). That pre-existing behaviour for characters XML can carry belongs to F-X312 (Q-S961-INT-11) and is not changed here.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, lines 147 to 157, "No read or save admits a literal character XML 1.0 cannot carry", including "Fallible free-text entry points refuse earlier, naming the one-based character position."
- `docs/hld/04-opc-and-packaging.md`, lines 727 to 732, the Word facade external hyperlink relationship paragraph that names `Document::add_hyperlink_relationship`.
- `docs/hld/10-bindings-spec.md` at 7059ba6e, lines 1784 to 1794, the Native story-scoped relationship paragraph, and lines 1805 to 1814, the story links paragraph with the F-X310 sentence on body appends.
- `docs/hld/10-bindings-spec.md` at 7059ba6e, line 3711, the precedent wording for an additive semver change in a published pre-1.0 crate.
- `docs/hld/14-development-backlog.md`, F-X311, lines 9347 to 9357.

## Approach

### Native API, decided under Q-S961-INT-09 and Q-S961-INT-10

Two additive methods on `impl Document` in `crates/rdocx/src/document.rs`. A checked method must not panic on an error the shared admission already returns (pass 1 S1), so each writer's existing body moves into a private staging helper that propagates the admission error with `?`. The infallible writer `.expect`s the helper with its current message, and the checked variant runs its character checks and then returns the helper's `Result`. The helpers are private, add no public surface and stay within option A.

`add_hyperlink_relationship` (`:43153-43164`) becomes:

```rust
pub fn add_hyperlink_relationship(&mut self, url: &str) -> String {
    self.stage_hyperlink_relationship(url)
        .expect("an in-memory document can install a hyperlink relationship")
}

/// Checked [`Self::add_hyperlink_relationship`]. A `url` holding a character
/// XML 1.0 cannot carry returns [`Error::Oxml`] naming `hyperlink URL` and the
/// one-based character position, and an exhausted relationship id range
/// returns its error, both before the model changes.
pub fn try_add_hyperlink_relationship(&mut self, url: &str) -> Result<String> {
    oxml_core::xml::reject_non_xml_characters("hyperlink URL", url)?;
    self.stage_hyperlink_relationship(url)
}

fn stage_hyperlink_relationship(&mut self, url: &str) -> Result<String> {
    let mut candidate = self.clone_for_staging();
    candidate.invalidate_layout();
    let owner = candidate.doc_part_name.clone();
    let id = candidate.add_external_relationship_checked(&owner, rel_types::HYPERLINK, url)?;
    candidate.register_pending_relationship(&owner, &id);
    self.commit_staged_mutation(candidate);
    Ok(id)
}
```

`append_hyperlink` (`:43123-43146`) becomes the same shape: `append_hyperlink` calls `self.stage_appended_hyperlink(text, url).expect("an in-memory document can install a hyperlink relationship")`, and

```rust
/// Checked [`Self::append_hyperlink`]. A `text` or `url` holding a character
/// XML 1.0 cannot carry returns [`Error::Oxml`] naming `hyperlink text` or
/// `hyperlink URL` and the one-based character position, text first, and an
/// exhausted relationship id range returns its error, all before the model
/// changes.
pub fn try_append_hyperlink(&mut self, text: &str, url: &str) -> Result<()> {
    oxml_core::xml::reject_non_xml_characters("hyperlink text", text)?;
    oxml_core::xml::reject_non_xml_characters("hyperlink URL", url)?;
    self.stage_appended_hyperlink(text, url)
}
```

`stage_appended_hyperlink(&mut self, text: &str, url: &str) -> Result<()>` holds the current `append_hyperlink` body verbatim, with `?` in place of the `.expect` at `:43126-43129` and `Ok(())` after `commit_staged_mutation`. Every helper statement before the commit touches only the staging candidate, so an admission error leaves `self` unchanged, and no trailing paragraph is created.

The infallible functions keep their signatures, their behaviour and their panic message. Each gains one doc sentence:
- `add_hyperlink_relationship`: "It does not check `url`. A character XML 1.0 cannot carry fails at save. [`Self::try_add_hyperlink_relationship`] refuses it first."
- `append_hyperlink`: "It does not check `text` or `url`. A character XML 1.0 cannot carry fails at save. [`Self::try_append_hyperlink`] refuses it first."

Both checked variants run every character check before the helper, so a character refusal stages nothing, reserves no id and, for `try_append_hyperlink`, creates no trailing paragraph on a document whose last block is not a paragraph. An exhausted id range is returned as `Error::Other("relationship id range is exhausted")`, the admission's own error, with the same atomicity. Neither checked variant contains a reachable `.expect`.

Semver:
- `rdocx` (published, 0.17.0): two additive public methods and two private helpers. No existing signature, return type, panic message or behaviour changes. This is the additive pre-1.0 change HLD 10:3711 describes, compatible within 0.17 under Cargo's rules. The release story picks the number.
- `rdocx-py` (`publish = false`) and the PyPI `rdocx` distribution: no Python signature, stub or `__all__` change. One route refuses earlier. Neither new method is bound.
- `oxml-core`, `oxml-opc`, `rdocx-oxml`, `rdocx-opc`, `rpptx` and the WASM and CLI crates: untouched.

### Python binding

In `PyParagraph::append_run`, inside the existing F-X310 Body-only block (`paragraph.rs:651-654`), check the URL after the text:

```rust
if matches!(&location, ParagraphLocation::Body(_)) {
    oxml_core::xml::reject_non_xml_characters(label, text)
        .map_err(|error| crate::rdocx_to_pyerr(py, rdocx::Error::from(error)))?;
    if let Some(url) = url {
        oxml_core::xml::reject_non_xml_characters("hyperlink URL", url)
            .map_err(|error| crate::rdocx_to_pyerr(py, rdocx::Error::from(error)))?;
    }
}
```

The comment above the block (`:647-650`) gains "and its URL" and keeps naming the placement reason. The staging call at `:614` stays the infallible `add_hyperlink_relationship`, because the relationship id must exist before the candidate edit, and checking there would reorder refusals that already exist (see Error order). Everything before the block edits only the staging candidate from `clone_for_staging`, including the staged relationship and its reserved id (`document.rs:26515`, F-X310 contract pass 3 verified facts), so the refusal changes nothing observable. No new dependency is needed, because `crates/rdocx-py/Cargo.toml` already depends on `oxml-core` at 7059ba6e.

**Labels and position.** `hyperlink URL` is new and sits beside the existing `hyperlink text` and `hyperlink tooltip` of the same operation, matching the `url` parameter name in Rust and Python. `try_append_hyperlink` reuses `hyperlink text`, the F-X310 label for the same value on the Python route. The message is `OXML parsing error: invalid value: <label> holds U+XXXX at character N, a character XML 1.0 cannot carry`. `N` is the one-based Unicode scalar index from `reject_non_xml_characters` (`crates/oxml-core/src/xml.rs:39-52`), not a byte or UTF-16 offset. Python `str` positions agree, because PyO3 rejects a lone surrogate before the call. Examples: `https://example.com/\x01` gives character 21, and `https://example.com/\U0001F600\x01` gives character 22 where UTF-16 would say 23 and bytes 25. The admitted set is `is_xml_1_0_character` (`xml.rs:391-396`): tab, LF, CR, U+0020 to U+D7FF, U+E000 to U+FFFD and U+10000 upward. Empty `url` and empty `text` stay accepted.

**Unchanged.** Every writer the inventory shows refusing keeps its class and message: the Cell, Related, header, footer, note and comment routes of `Paragraph.add_hyperlink`, `Document.add_hyperlink_to_story`, `Document.set_hyperlink_url`, the HTML importers, the two-level route refusal, internal links and the mail merge source. The shared admission `add_external_relationship_checked` gains no check (see Rejected alternatives). The infallible Native writers stay accept then fail, by contract, and point at their checked variants.

### Error order after the change

`Paragraph.add_hyperlink(text, url, tooltip=...)` with an external `url` on a Body route paragraph:
1. Stale handle, from `validate` in `add_hyperlink` and in `append_run`.
2. `anchor` raises `NotImplementedError`, a missing `url` raises `TypeError`, and a leading `#` takes the internal path with its own order.
3. The staged route read and the unchecked staged relationship.
4. The candidate edit: an invalid tooltip raises `XmlError` `hyperlink tooltip`, an index past the paragraph list raises `RdocxError`.
5. The publication route: a two-level control paragraph raises `RdocxError`.
6. F-X310: invalid text raises `XmlError` `hyperlink text`.
7. F-X311: an invalid URL raises `XmlError` `hyperlink URL`.
8. Publication refusals from `prepare_word_revision`.

No input that the F-X310 wheel refuses before publication changes class or message. An input that would fail both 7 and 8 now raises the URL refusal first. The inventory found no Body input of that kind. Text precedes URL because F-X310's approved step 6 already decides invalid text with a bad URL, and the argument order is `(text, url)`. Other routes keep their existing order, in which the story relationship refusal precedes the tooltip and text refusals.

`try_add_hyperlink_relationship`: the URL check, then the staging helper, whose only refusal is the id range. `try_append_hyperlink`: the text check, then the URL check, then the staging helper. The character checks precede `clone_for_staging`, id reservation and paragraph creation, so a bad character on an exhausted document reports the character.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Early refusal of a non-XML character in an external hyperlink URL, Python | `Paragraph.add_hyperlink(text, url)` on a Body route paragraph, direct and one level inside a block content control | `oxml_core::xml::reject_non_xml_characters`, label `hyperlink URL`, in `append_run` after the F-X310 text check | Call result, held paragraph text and run count, held run usability, `to_bytes`, a later valid link, save and reopen |
| Early refusal, Native checked relationship | `Document::try_add_hyperlink_relationship` | Same provider and label, before any staging, then the private `stage_hyperlink_relationship` returning the admission error | Return value, `to_bytes`, id of the next relationship, exhausted range, save and reopen |
| Early refusal, Native checked append | `Document::try_append_hyperlink` | Same provider, labels `hyperlink text` then `hyperlink URL`, before any staging or paragraph creation, then the private `stage_appended_hyperlink` | Return value, `to_bytes`, paragraph count, a later valid append, exhausted range, save and reopen |
| Unchanged, accept then fail by contract | `Document::add_hyperlink_relationship`, `append_hyperlink`, and the callers of the first: `html.rs:4144`, the Python body and cell routes and the EPUB tests | No check, documented to point at the checked variant. They `.expect` the same helper with the same message, so an exhausted range still panics | Return value, the OPC save refusal and the exhaustion panic |
| Unchanged, already refusing | Python Cell, Related, header, footer, note and comment `add_hyperlink`, `add_hyperlink_to_story`, `set_hyperlink_url`, `from_html`, `insert_html`, Native story writers | Checked publication or staged reopen, `PackageError` or `Error::Opc` naming the relationship part, line and column | Class, message family and unchanged bytes |
| Excluded | Markdown (percent-encodes), C0 HTML `href` (dropped), mail merge (own label), imports and comparison (copied targets), raw `oxml-opc` relationship model, rpptx | Their existing admission | Recorded in the inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Python Body external link, invalid URL | Each `_FX311_INVALID_URLS` sample raises `rdocx.XmlError` whose `str()` is exactly `OXML parsing error: invalid value: hyperlink URL holds <position>, a character XML 1.0 cannot carry`. Bytes, held text `"held body"`, one run and a held run are unchanged. A following valid link yields the same document and relationship parts as on a fresh twin. Save and reopen succeed with no hyperlink | HLD 04:147-157, `xml.rs:39-52` | A1 |
| Python Body external link, valid URL | `_FX311_VALID_URLS` return a `Run`. Saved `word/document.xml` and `word/_rels/document.xml.rels` equal between two constructions and equal the predecessor wheel digests. Reread URLs equal the predecessor reread | `xml.rs:391-396` | A2 |
| Python Body order | Section "Error order", steps 1 to 7 | `paragraph.rs:588-684` and `:1073-1098` | A3 |
| Already refusing routes | Exact type `PackageError`, message matching `^OPC package error: /word/_rels/[a-z0-9]+\.xml\.rels holds U\+0001 at line \d+, column \d+, a character XML 1.0 cannot carry$`, no `hyperlink URL`, unchanged bytes | Inventory logs | A4, A5, A6 |
| `try_add_hyperlink_relationship` | Invalid URL: `Err(Error::Oxml)`, `to_string()` exactly the Python message, unchanged `to_bytes()`, and the next valid call returns the same id and bytes as a fresh twin. Valid URL, including `""`: `Ok(id)` equal to the infallible call's id on a twin, with equal bytes. Exhausted range: `Err(Error::Other)` whose `to_string()` is exactly `relationship id range is exhausted`, unchanged package bytes | `document.rs:41644-41647` precedent, `:6392-6414` | A7, A8, A13 |
| `try_append_hyperlink` | Invalid text with a valid URL: `hyperlink text` and the text position. Valid text with an invalid URL: `hyperlink URL`. Both invalid: `hyperlink text`. Each before change, including on an empty body and on a body ending in a table, where no paragraph is created. Valid input: bytes equal to `append_hyperlink` on a twin. Exhausted range with valid input: the same `Error::Other`, unchanged package bytes and paragraph count | Same precedent, F-X310 label | A10, A11, A13 |
| Infallible Native writers | `add_hyperlink_relationship` and `append_hyperlink` with a bad URL return normally and `to_bytes()` returns `Error::Opc` naming `/word/_rels/document.xml.rels`. On an exhausted range each panics with exactly `an in-memory document can install a hyperlink relationship: Other("relationship id range is exhausted")` and leaves the package bytes unchanged | `document.rs:43123-43164` | A9 |
| Native story writers | `add_hyperlink_relationship_to_story`, `add_hyperlink_to_story` and `set_hyperlink_url` with a bad URL return `Error::Opc` naming the relationship part, with unchanged `to_bytes()` | `document.rs:35937`, `:35882`, `:38970` | A9 |

## Dependency readiness

The backlog says none. F-X310 is integrated on `sprint/s96.1` at 7059ba6e and still listed in-progress in `CURRENT_SPRINT.md`. F-X311 edits the F-X310 block in `append_run`, relies on the `oxml-core` dependency it added and extends its approved order, so claim F-X311 from a canonical Base at or after 7059ba6e. F-X312 (Q-S961-INT-11), registered at bb20f40f, declares `**Depends on**: F-X311` (`docs/hld/14-development-backlog.md:9363`). F-X311 is therefore its provider: F-X312 can be designed against this contract but not claimed until F-X311 is done. F-X313 (Q-S961-INT-12), registered at 41e04fb6, also declares `**Depends on**: F-X311` (`docs/hld/14-development-backlog.md:9375`). F-X311 depends on nothing in F-X312 or F-X313 (pass 1 N1). No other in-sprint plan edits `append_run` or the Native hyperlink writers.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | `_fx310_body_paragraph("direct")` and `("block_control")`. For each `_FX311_INVALID_URLS` sample, `add_hyperlink("link", sample)` | `XmlError`, `str()` exactly as in the contract table with the sample's position. Unchanged `to_bytes()`, `paragraph.text == run.text == "held body"`, one run. Then `add_hyperlink("link", "https://example.com/ok")` gives `word/document.xml` and the relationship part equal to a fresh twin given only that call. Save and reopen succeed | Python installed | Legs `url_direct`, `url_block_control` of `test_body_external_hyperlink_url_refuses_non_xml_characters`. RED on the predecessor wheel (`DID NOT RAISE`), GREEN fixed | Final installed Python suite |
| A2 | The A1 placements, `_FX311_VALID_URLS` | Returned run reads `"link"`. Parts equal across two constructions. Digests and reread URLs equal the predecessor wheel run, recorded in the progress file | Python installed | Leg `url_valid`. GREEN on both | none |
| A3 | Direct body paragraph, bad URL `https://example.com/\x01`: stale handle, `anchor=`, tooltip `"\x02"`, a two-level control paragraph, then text `"\x01"` with the bad URL, then text `"link"` with the bad URL | In order: `StaleElementError`, `NotImplementedError` matching `add_internal_hyperlink`, `XmlError` matching `hyperlink tooltip holds U\+0002`, `RdocxError` matching `no checked physical owner`, `XmlError` matching `hyperlink text holds U\+0001 at character 1,`, and last `XmlError` matching `hyperlink URL holds U\+0001 at character 21,`. Bytes unchanged after each | Python installed | Leg `url_order`. RED at the last step on the predecessor wheel, GREEN fixed | none |
| A4 | `add_hyperlink("link", bad)` on a cell (`add_table(1, 1)`), the Related fixture, a header paragraph, a footnote paragraph and a comment paragraph | Exact type `PackageError`, message matching the contract regex with the owner's part, no `hyperlink URL`, unchanged bytes | Python installed | Leg `url_routes`. GREEN on both | none |
| A5 | `add_hyperlink_to_story(story, "link", bad)` on body, header and comment stories. `set_hyperlink_url(link, bad)` on a body link (in place), a header link (in place) and a `w:anchor` link (new relationship) | Same as A4 | Python installed | Leg `url_story`. GREEN on both | none |
| A6 | `Document.from_html` and `insert_html(after=...)` with `href="https://example.com/\uffff"` | Exact type `PackageError` naming `/word/_rels/document.xml.rels` and `U+FFFF`. `insert_html` leaves bytes unchanged | Python installed | Leg `url_importers`. GREEN on both | none |
| A7 | Additive API check. Native `Document::new()` plus a paragraph. `try_add_hyperlink_relationship` with each `FX311_INVALID_URLS` Rust literal | `Err`, `to_string()` exactly `OXML parsing error: invalid value: hyperlink URL holds <position>, a character XML 1.0 cannot carry`. `to_bytes()` unchanged. The next `try_add_hyperlink_relationship("https://example.com/ok")` returns the id a fresh twin returns, and the documents' bytes are equal | Native | `checked_hyperlink_relationship_refuses_non_xml_url_before_change` in `crates/rdocx/src/document.rs` `mod tests`, beside `append_hyperlink_round_trips` (`:86637`). GREEN on the fixed source. Discriminated by N1 and N5. Not a predecessor RED: the method does not exist there (pass 1 D1) | none |
| A8 | Additive API check. Same test, each `FX311_VALID_URLS` literal | `Ok(id)`. Equal id and `to_bytes()` to `add_hyperlink_relationship` on a twin. Reopen yields the same `hyperlink_url` as the twin | Native | Same test | none |
| A9 | `infallible_hyperlink_writers_and_story_writers_keep_their_url_contract` in the same module: `add_hyperlink_relationship("https://example.com/\u{1}")` and, on a fresh document, `append_hyperlink("link", "https://example.com/\u{1}")`. Then, on a `set_header` document with one valid header link from `add_hyperlink_to_story`, the three Native story writers with the bad URL. Then `append_hyperlink("link", "https://example.com/ok")` on a fresh `Document::new()`, printing the sha256 of the saved `word/document.xml` and `word/_rels/document.xml.rels`. Last, both infallible writers with a valid URL on the A13 exhausted fixture, under `std::panic::catch_unwind(AssertUnwindSafe(..))` as `image_facades_fail_before_mutating_on_relationship_exhaustion` does (`document.rs:77647`) | Both infallible calls return and `to_bytes()` errors with `/word/_rels/document.xml.rels holds U+0001 at line`. Each story writer returns an error whose `to_string()` starts `OPC package error: /word/_rels/header1.xml.rels holds U+0001 at line`, with unchanged `to_bytes()`. The valid `append_hyperlink` digests printed on the predecessor and on the fixed source are equal, recorded in the progress file (pass 2 N3). On the exhausted fixture each infallible writer panics with a `String` payload equal to exactly `an in-memory document can install a hyperlink relationship: Other("relationship id range is exhausted")`, the `Result::expect` format of the unchanged message and error, and the package bytes are unchanged (pass 2 N1) | Native | Native predecessor control. It uses no new API, so it compiles and passes on the predecessor and on the fixed source, and pins the infallible contract the helper refactor must keep | none |
| A10 | Additive API check. `checked_append_hyperlink_refuses_non_xml_text_and_url_before_change` in the same module. Documents: `Document::new()`, one with a paragraph, one whose body ends in a table. For each `FX311_INVALID_TEXTS` literal with a valid URL, each `FX311_INVALID_URLS` literal with text `"link"`, and `("\u{1}", "https://example.com/\u{1}")` | Text cases: `hyperlink text holds <position>`. URL cases: `hyperlink URL holds <position>`. Both invalid: `hyperlink text holds U+0001 at character 1`. Each exact, with unchanged `to_bytes()` and paragraph count. The next valid `try_append_hyperlink("link", "https://example.com/ok")` gives bytes equal to a fresh twin | Native | GREEN on the fixed source. Discriminated by N2, N3, N4 and N5. Not a predecessor RED (pass 1 D1) | none |
| A11 | Additive API check. Same test, valid input: the `FX311_VALID_URLS` literals with text `"link"`, and the `_FX310_VALID` text literals with `https://example.com/ok`, on each document shape | `Ok(())`. `to_bytes()` equal to `append_hyperlink` on a twin. Reopen yields the same `links()` | Native | Same test | none |
| A12 | Rerun `scripts/run_url_inventory.py` and `run_import_inventory.py` on the fixed wheel | Compared with the F-X310 wheel run (`logs/url-inventory-fixed-r3.json`), exactly these rows change, each to the `hyperlink URL` refusal with unchanged bytes: `paragraph_add_hyperlink` `body_direct_fresh|bad_url` and `body_block_control|bad_url`, `order` `bad url position astral`, and the five `valid` rows `invalid body_direct_fresh|...`. Every other row, and the whole import inventory, is equal | Python installed | Recorded diagnostic in the progress file | none |
| A13 | Additive API check, in both A7 and A10 tests. The exhausted fixture of `image_facades_fail_before_mutating_on_relationship_exhaustion` (`document.rs:77647-77660`): a `Document::new()` package whose `/word/document.xml` relationships gain `rId4294967295` through `add_with_id`, reopened with `Document::from_bytes`. Call `try_add_hyperlink_relationship("https://example.com/ok")`, `try_append_hyperlink("link", "https://example.com/ok")`, and each with the URL `https://example.com/\u{1}` | Valid URL: `Err` whose `to_string()` is exactly `relationship id range is exhausted`, no panic, package bytes and paragraph count unchanged. Bad URL: the `hyperlink URL` character error, because the check precedes staging | Native | GREEN on the fixed source. Discriminated by N5, which panics | none |

Semantic predecessor RED for the story (pass 1 D1): the Python legs `url_direct`, `url_block_control` and `url_order` fail with `DID NOT RAISE` on the predecessor wheel, through the existing public `Paragraph.add_hyperlink`. A9 is the Native predecessor control: it shows on the predecessor that the infallible writers accept a bad URL and fail at `to_bytes`. A7, A8, A10, A11 and A13 are additive API checks, GREEN on the fixed source and discriminated by mutants N1 to N5. The E0599 compile error on the predecessor may be noted for information and is not a RED.

Backlog promises: inventory of every writer (inventory section, A12), refusal before change with the one-based position wherever a writer accepts and fails at save (A1, A3, A7, A10), checked variants that return rather than panic on a modelled admission error (A13), routes that already refuse keep class and message (A4, A5, A6, A9), Native API decision with a semver statement (Approach, Q-S961-INT-09, Q-S961-INT-10), predecessor RED and fixed GREEN (Test plan), independent review and its own labelled commit (checklist), hash harness unchanged (Hash harness).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Direct and block-control Body, first, interior and astral-prefixed invalid characters, NUL, U+000B, U+FFFE, U+FFFF | Refusal naming `hyperlink URL` and the scalar position | No check, a direct-only check (`index_path().len() == 1`), a C0-only check, a byte or UTF-16 position |
| C2 | Body, valid controls, C1 controls, astral, U+FFFD, empty | Accepted, predecessor bytes | An over-broad check (`is_control`, as rpptx uses), or one refusing empty |
| C3 | Refusal then a valid link, Python and both Native variants | Same bytes as a fresh twin | A check after the staged relationship is committed, a refused call that leaks its reserved id, or a refused append that leaves a created paragraph |
| C4 | Stale, anchor, tooltip, two-level, invalid text, each with a bad URL | Existing refusal first, URL refusal last | A check at the staging call (`paragraph.rs:614`), which would preempt tooltip and two-level, or a URL check before the F-X310 text check |
| C5 | Cell, Related, header, footnote, comment `add_hyperlink`, story writers, importers | `PackageError` naming the relationship part | A check in the shared `add_external_relationship_checked`, or the binding calling the checked Native variant on the Cell route |
| C6 | `try_add_hyperlink_relationship`, invalid and valid, twin comparison | Refusal before staging, parity on valid input | A checked variant without the check, or one that checks after delegating |
| C7 | `try_append_hyperlink`, invalid text, invalid URL, both, valid, on empty, paragraph and table-ending bodies | Text label before URL label, refusal before any paragraph creation, parity on valid input | A URL-only check, URL checked before text, a check after delegating, or a wrong label |
| C8 | Native infallible and story writers with a bad URL, and the infallible writers on an exhausted range | Unchanged, including the exhaustion panic and its message | A panicking infallible function on a bad URL, a shared admission check, or a helper refactor that changes the infallible panic |
| C9 | Both checked variants on an exhausted range, with a valid and a bad URL | `Err` with the admission message, no panic, nothing changed. A bad character is reported first | A checked variant that delegates to the infallible writer (the revision 2 shape), or a helper that commits before the admission |

Omitted axes: footer, footer cell and endnote share the header and footnote story path and are covered by the inventory. Two-level control is covered by A3. Python-docx shared relationships for `set_hyperlink_url` take the same new-relationship path as the `w:anchor` case. Markdown and C0 HTML `href` do not reach a relationship. `try_append_hyperlink` has no tooltip or placement argument, so its only order is text then URL. The WASM and CLI crates expose no hyperlink writer.

## Rejected alternatives

- A check inside `add_external_relationship_checked`. It would turn every already-refusing route (Cell, Related, header, notes, comments, `add_hyperlink_to_story`, `set_hyperlink_url` new relationship, HTML importers) from `PackageError` into `XmlError`, against the routing rule, would make the infallible writers panic through their `.expect`, and would still miss the in-place retarget at `document.rs:39045`.
- Calling `try_add_hyperlink_relationship` at the binding's staging site. The relationship is staged before the tooltip edit and the publication route, so a bad URL would preempt the tooltip `XmlError` and the two-level `RdocxError` raised today.
- Option B, binding-only, declined under Q-S961-INT-09. It leaves the Native writers that accept and fail.
- Option C, fallible signatures, declined under Q-S961-INT-09. Breaking for `rdocx`, about forty call sites, and `epub_rejects_forbidden_xml_1_0_characters_in_output_values` (`crates/rdocx/src/epub.rs:5900-5922`) needs the unchecked call.
- Option D, the infallible function delegating and panicking as `set_header` does (`document.rs:43270-43284`), declined under Q-S961-INT-09. It breaks the Python cell route and that EPUB test.
- Checked variants that delegate to the infallible writers and document a `# Panics` case for id exhaustion (pass 1 S1 option b). A `try_` method would still panic on an error the admission already returns, which is reachable from an opened package.
- A URL-only `try_append_hyperlink`, declined under Q-S961-INT-10. A checked variant that still accepts unsavable text would not be save-safe.
- A `#[doc(hidden)]` Native preflight shared by the binding, in the shape of `preflight_checked_paragraph`. It would add hidden public surface to deduplicate one label literal. The label is pinned by exact-message tests on both sides instead.
- Sanitizing or percent-encoding the URL. HLD 04 forbids sanitization at this boundary.
- Fixing tab, LF and CR normalization here. Routed to F-X312 under Q-S961-INT-11.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New parametrized `test_body_external_hyperlink_url_refuses_non_xml_characters` in `crates/rdocx-py/tests/test_core.py`, placed after `test_body_paragraph_text_refuses_non_xml_characters` (`:14653`), reusing `_fx310_body_paragraph`, `_FX310_BOOKMARK`, `_replace_document_body` (`:757`), `_fx286_related_p1` (`:23611`) and `_fx286_related_item` (`:23626`). Legs `url_direct`, `url_block_control`, `url_valid`, `url_order`, `url_routes`, `url_story`, `url_importers`. Run on an installed wheel built from the claim Base in its own target, hash recorded | RED: `url_direct`, `url_block_control`, `url_order` fail with `DID NOT RAISE`. GREEN: the other four. A2 digests recorded |
| local scoped | regression | Same test against a fresh wheel from the fixed source in a new target | GREEN on every leg, A2 digests equal |
| local scoped | regression | Native predecessor control `infallible_hyperlink_writers_and_story_writers_keep_their_url_contract` (A9) in `crates/rdocx/src/document.rs` `mod tests`, `cargo test -p rdocx --lib infallible_hyperlink_writers -- --nocapture` on a predecessor export that holds only this new test, because the two additive API check tests name methods the predecessor lacks and would stop the shared lib test binary compiling (pass 2 N2), then on the fixed source with all three | Passes on both, showing the infallible accept then fail, the story writer refusals and the exhaustion panic are unchanged by the helper refactor. The valid `append_hyperlink` digests are equal across the two runs |
| local scoped | additive API check | `checked_hyperlink_relationship_refuses_non_xml_url_before_change` (A7, A8, A13) and `checked_append_hyperlink_refuses_non_xml_text_and_url_before_change` (A10, A11, A13) in the same module, `cargo test -p rdocx --lib checked_` on the fixed source | Pass. They are not run as a predecessor RED. The predecessor E0599 may be noted for information |
| local scoped | regression | Python mutant wheels, each from its own export and target: M1 Body-only `try_add_hyperlink_relationship` at the staging site, M3 the check in `add_external_relationship_checked`, M4 the URL check before the F-X310 text check | M1 RED exactly in `url_order`. M3 RED at least in `url_routes`, `url_story` and `url_importers` (the infallible `.expect` also turns the Body and Cell routes into a panic), and in Native A9 when the Native tests run on the M3 export. M4 RED exactly in `url_order` |
| local scoped | additive API check | Native mutants, each its own export, `cargo test -p rdocx --lib hyperlink_` (the three tests): N1 `try_add_hyperlink_relationship` stages before checking, N2 `try_append_hyperlink` without the text check, N3 `try_append_hyperlink` checks URL before text, N4 `try_append_hyperlink` stages before checking, N5 both checked variants delegate to the infallible writers instead of the helpers | N1 RED in A7 (bytes changed). N2 RED in A10 (text cases return `Ok`). N3 RED in A10 (both-invalid case names `hyperlink URL`). N4 RED in A10 (bytes and paragraph count changed). N5 RED in A13 (panic). Every other Native test passes |
| local scoped | regression | Existing controls at 7059ba6e: Python `test_hyperlinks_are_added_to_paragraphs_and_stories` (`:3833`), `test_hyperlinks_are_retargeted_or_removed_in_every_story` (`:1738`), `test_a_stale_hyperlink_snapshot_never_edits_another_link` (`:1780`), `test_fx202_heading_links_reuse_bookmark_and_reject_foreign_stale_targets` (`:6796`), `test_issue432_hyperlink_style_and_numbering_survive_real_publishers` (`:17640`), all thirteen legs of `test_body_paragraph_text_refuses_non_xml_characters`. Native `append_hyperlink_round_trips` (`document.rs:86637`), `paragraph_hard_break_and_table_cell_hyperlink_round_trip` (`:86661`), `writer_hyperlink_tooltip_and_table_indent_round_trip` (`:86695`), `epub_rejects_forbidden_xml_1_0_characters_in_output_values` (`epub.rs:5900`), `epub_drops_malformed_absolute_hyperlink_uris_with_diagnostics` (`:5925`) | Unchanged on predecessor and fixed |
| local scoped | regression | A12 inventory rerun on the fixed wheel | Only the stated rows change |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo check -p rdocx -p rdocx-py --all-targets`, strict clippy on both, `cargo doc -p rdocx --no-deps` for the two new intra-doc links, `python3 scripts/prose_check.py` | Pass |
| final sprint | risk rider | `/verify --full` step 10, Packaging (`.claude/commands/verify.md:180-214`): `cargo publish --workspace --dry-run` with every publishable internal crate patched to local source, then the assertion that every generated `.crate` is below the crates.io 10 MiB limit. The `rdocx` archive carries both new methods. Also step 8 WASM, step 9 docs (`cargo doc --workspace --no-deps` with `-D warnings`), the complete installed Python suite, workspace tests with the binding excludes and the hash harness (pass 1 N2) | Pass, harness unchanged |

Test gate: regression. The M2 mutant (checked variant on the Cell route at staging) and a route-wide late check are optional. The late route-wide check is observationally equivalent, because every non-Body route refuses before the slot, as F-X310 recorded for its A10.

Sample constants, written as ASCII escapes in both languages:
- `_FX311_INVALID_URLS` and `FX311_INVALID_URLS`: `"https://example.com/\x01"` at character 21, `"\x00"` at 1, `"https://example.com/ok\x0b"` at 23, `"https://example.com/\U0001F600\x01"` at 22, `"https://example.com/\ufffe"` and `"https://example.com/\uffff"` at 21. Rust spells them `\u{1}`, `\u{0}`, `\u{b}`, `\u{1F600}`, `\u{FFFE}` and `\u{FFFF}`.
- `_FX311_VALID_URLS` and `FX311_VALID_URLS`: `"https://example.com/a\tb"`, `"...a\nb"`, `"...a\rb"`, `"https://example.com/\x7f"`, `"https://example.com/\x85"`, `"https://example.com/\U0001F600"`, `"https://example.com/\ufffd"` and `""`.
- `FX311_INVALID_TEXTS`: the `_FX310_INVALID` samples (`test_core.py:14569-14576`) as Rust literals, with the same positions.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the Word facade paragraph at lines 727 to 732: after "remain intact.", add "`Document::add_hyperlink_relationship` and `Document::append_hyperlink` do not check their text or URL, so a character XML 1.0 cannot carry fails at save. The additive checked `Document::try_add_hyperlink_relationship` and `Document::try_append_hyperlink` refuse such a value with `Error::Oxml` before the model changes, naming `hyperlink text` or `hyperlink URL`, text first, and the one-based character position. They return an exhausted relationship id range as an error rather than panicking."
- `docs/hld/10-bindings-spec.md`, the Native story-scoped relationship paragraph, after "These additions do not add a trait, generic parameter, or WASM or CLI surface." (7059ba6e:1792-1793): "The document-part writers `Document::add_hyperlink_relationship` and `append_hyperlink` keep their infallible signatures. Their additive checked variants `try_add_hyperlink_relationship(url) -> Result<String>` and `try_append_hyperlink(text, url) -> Result<()>` refuse a character XML 1.0 cannot carry before any change, as HLD 04 states, and add no Python, WASM or CLI surface."
- `docs/hld/10-bindings-spec.md`, the story links paragraph, after "internal links keep their `internal hyperlink` refusal." (7059ba6e:1814): "The same body paragraphs refuse an external `url` character XML 1.0 cannot carry with `XmlError` naming `hyperlink URL` and the one-based character position, after the text refusal and before any change. Table-cell links already refuse such a URL inside their checked edit, related-story links when their story relationship is staged, and `Document.add_hyperlink_to_story` and `Document.set_hyperlink_url` in their staged package check, each before publication with `PackageError` naming the relationship part, line and column." (INT clarification 1: the cited Cell, Related, story and set routes refuse at `replace_story_content` through `edit_cell_paragraph` (`crates/rdocx/src/document.rs:38804`, `:38839`, `:36854`), at `add_hyperlink_relationship_to_story` staging (`crates/rdocx-py/src/paragraph.rs:611`, `document.rs:35959`), at `document.rs:35916-35917` and at `document.rs:39093`, so none reaches publication. Found by microscope pass 1 of the implementation, no behaviour change.)
- `docs/hld/14-development-backlog.md`, the F-X311 entry at lines 9347 to 9357: add "Under Q-S961-INT-09 and Q-S961-INT-10 the approved shape adds `Document::try_add_hyperlink_relationship` and `Document::try_append_hyperlink`, the latter checking text before URL, without changing the infallible writers, and checks the Python body route URL after its text refusal. Carriable whitespace in URLs is F-X312." Also extend its **Spec reference** line (`:9353`) with "04-opc-and-packaging.md Word facade external hyperlink relationships, 10-bindings-spec.md Native story-scoped relationship operations", the two paragraphs this plan edits (pass 1 N4). The matching `BACKLOG.md` and `CURRENT_SPRINT.md` rows are tracker metadata the INT records.

## Risk routing

- **Public API of a published crate** (`docs/hld/10-bindings-spec.md`, `CLAUDE.md` structural rules): the semver statement in Approach covers `try_add_hyperlink_relationship` and `try_append_hyperlink`, both additive in `rdocx`. The final gate is `/verify --full` step 10 (`.claude/commands/verify.md:180-214`): the patched `cargo publish --workspace --dry-run` and the 10 MiB `.crate` assertion. These two methods are the only new public surface, the two staging helpers are private, and the story and the user's answers ask for both.
- **WASM or PyO3 bindings** (`docs/hld/10-bindings-spec.md`): `cargo check --target wasm32-unknown-unknown -p rdocx-wasm -p rpptx-wasm` at the final gate, since `rdocx-wasm` depends on `rdocx`. Workspace tests keep `--exclude rdocx-py --exclude rpptx-py`. No stub or `__all__` change, and neither new method is bound.
- **Shared semantic behavior with multiple consumers** (`.claude/skills/differential-testing.md`): the consumer map and the same bad URL compared across `Paragraph.add_hyperlink` routes, `add_hyperlink_to_story`, `set_hyperlink_url`, the importers and the four Native document-part writers, at call, `to_bytes`, save and reopen (A1 to A12).
- **Grammar, scope, compatibility mode or empty collection**: empty URL and text, zero and one invalid character, first, interior and astral positions, valid controls, and empty, paragraph and table-ending bodies for `try_append_hyperlink` (C1, C2, C7).
- Not triggered: no parser or serializer change, no new crate edge (`rdocx` and `rdocx-py` already depend on `oxml-core`), no trait, generic, module, file or flag.

## Hash harness

Unchanged. `scripts/hash_harness.py` runs `crates/rdocx/examples/generate_all_samples.rs` (`scripts/hash_harness.py:319-330`), which calls none of `add_hyperlink_relationship`, `append_hyperlink` or the checked variants, and the harness does not run rdocx-py. So the harness gives no evidence for this story either way (pass 2 N3). The predecessor byte evidence is separate for each infallible writer. For `add_hyperlink_relationship` it is A2, whose Python body route reaches exactly that call and whose saved part digests must equal the predecessor wheel's. For `append_hyperlink`, which has no binding, it is the valid-append digest A9 prints on the predecessor and on the fixed source. A8 and A11 compare checked and infallible writers within the fixed source only.

## Implementation checklist

- [x] Recheck that the claim Base is at or after 7059ba6e and that the source pins above still hold
- [x] Predecessor RED: Python wheel from the claim Base with the new legs, hash and A2 digests recorded, `url_direct`, `url_block_control` and `url_order` failing. Native predecessor control A9 passing on a predecessor export that holds only that test, with its `append_hyperlink` digests recorded
- [x] Move the `add_hyperlink_relationship` body into private `stage_hyperlink_relationship` returning `Result<String>`, keep the infallible `.expect` message, add `try_add_hyperlink_relationship` and the doc sentence, in `crates/rdocx/src/document.rs`
- [x] Move the `append_hyperlink` body into private `stage_appended_hyperlink` returning `Result<()>`, keep the infallible `.expect` message, add `try_append_hyperlink` and the doc sentence, in the same file
- [x] Add the URL check and comment in the F-X310 Body block of `PyParagraph::append_run`
- [x] Add the Native predecessor control (A9), the two additive API check tests (A7, A8, A10, A11, A13) beside `append_hyperlink_round_trips`, and the Python test after the F-X310 test, all samples as ASCII escapes
- [x] GREEN on a fresh fixed wheel and the fixed Native source, then Python mutants M1, M3, M4 and Native mutants N1 to N5, each in its own export and target
- [x] Rerun the existing controls and the A12 inventory, record exits and counts from the runs themselves
- [x] `cargo doc -p rdocx --no-deps` clean for both new doc links
- [x] HLD 04, both HLD 10 sentences, and the HLD 14 F-X311 sentence and spec reference
- [x] Labelled behaviour commit `F-X311, refuse non-XML characters in hyperlink URLs before publication`, one commit, with `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every promised operation has an entry point and an A-ID: the Python Body refusal (A1, A3), valid parity (A2), each already-refusing writer (A4 to A6, A9), `try_add_hyperlink_relationship` (A7, A8, A13), `try_append_hyperlink` (A10, A11, A13) and the inventory (A12). The semantic predecessor RED is the three Python legs, A9 is the Native predecessor control, and the Native checked variants are additive API checks discriminated by N1 to N5. Both new Rust methods are deliberately not exposed to Python, WASM or CLI: Python reaches the rule through `Paragraph.add_hyperlink`, and no binding exposes `add_hyperlink_relationship` or `append_hyperlink`. Signatures, labels and order appear once, in Approach, and the tables refer back. No cached projection or performance budget is involved. Each check is linear in its argument's length. No question remains open. Q-S961-INT-12 is answered as F-X313, outside the character scope. The plan stays a draft until independent review and INT approval.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-08 | F-X311 all | Register the external URL defect as its own story, refusing where a writer accepts and fails at save, keeping refusing routes unchanged, with a Native API decision | Answered by the user on 2026-11-12, registered at 43ecf281 |
| Q-S961-INT-09 | F-X311 A7 to A9, HLD 04, HLD 10 | Native API shape for `add_hyperlink_relationship`. Options A additive checked variant, B binding-only, C fallible signatures, D panic | Answered by the user on 2026-11-12, relayed by the claude INT: option A, `try_add_hyperlink_relationship(&mut self, url: &str) -> Result<String>`, the infallible function unchanged apart from its doc sentence |
| Q-S961-INT-10 | F-X311 A9 to A11, HLD 04, HLD 10 | Whether `append_hyperlink` gets a checked variant, and what it checks | Answered by the user on 2026-11-12, relayed by the claude INT: yes, `try_append_hyperlink(&mut self, text: &str, url: &str) -> Result<()>`, checking `hyperlink text` and then `hyperlink URL` |
| Q-S961-INT-11 | F-X312, none in F-X311 | Tab, LF and CR in an external URL are carriable but not preserved: the body route rereads them as a space, and the story route raises "authored hyperlink relationship was lost" | Answered by the user on 2026-11-12, relayed by the claude INT: a new S96.1 story, registered separately by the INT as F-X312, not part of F-X311 |
| Q-S961-INT-12 | none in F-X311 | Python body and cell `Paragraph.add_hyperlink` reach the infallible `add_hyperlink_relationship` and raise `PanicException` on an opened package whose main relationships hold `rId4294967295` (`logs/exhausted-fixed-r3.json`), where the story route raises `RdocxError`. Recommendation: register separately. Switching the binding staging call to `try_add_hyperlink_relationship` would also move the URL check ahead of the tooltip and two-level refusals, which this plan rejects, so the repair needs its own placement decision | Answered by the user on 2026-11-12, relayed by the claude INT: new S96.1 story F-X313, registered at 41e04fb6 (`docs/hld/14-development-backlog.md:9371`), which depends on F-X311 and is outside F-X311 scope |

## Local provider checkpoint, 2026-11-12

The claude INT approves the scoped local gate below as the genuine LOCAL provider gate for the formal consumers F-X312 and F-X313, under the run-sprint dependency-prefix route. It actually passed: the installed Base wheel RED and fixed wheel GREEN 7 of 7, the Native predecessor control A9 and additive checks A7, A8 and A10 to A13, mutants M1, M3, M4 and N1 to N5 failing exactly as planned, the A2 and A12 byte and inventory evidence, strict lint, format, docs and prose, and independent microscope passes 1 and 2 with 0 defects and 0 smells. The local provider source is integrated at `a9214f07`, the squash of the reviewed worker commit `f36876d9`, and no product file changed after it on `sprint/s96.1`. It is an ancestor of the canonical Base each consumer claims from. Every final sprint obligation stays pending: the complete installed Python suite, workspace tests, the WASM check, workspace docs, the patched publish dry run with the 10 MiB assertion and the hash harness. No AS_BUILT or SPRINT_TRACKER entry is written here.

