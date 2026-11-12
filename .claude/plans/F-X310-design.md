# F-X310, Refuse unsavable characters in body Paragraph.text before publication

**Status**: approved
**Sprint**: S96.1
**Size**: S
**Depends on**: none
**Test gate**: regression

The user routed this defect to a new S96.1 story on 2026-11-12 under Q-S961-INT-06, choosing a character-only refusal in its own labelled commit. Source facts below are pinned to canonical `sprint/s96.1` at 4f2eb0e6, whose product source equals 0d3b0698. Revision 2 answers design contract pass 1 (`.claude/reviews/F-X310-design-contract-pass-1.md`, 3 defects, 4 smells, 4 nitpicks) by finding ID. Pass 2 (`.claude/reviews/F-X310-design-contract-pass-2.md`) closed all eleven with 0 defects, 0 smells and 3 nitpicks, which this revision also applies. Approved by the claude INT on 2026-11-12 under the authorized /run-sprint workflow. Approval supplies no claim, implementation or executed qualification. The RED run must confirm the Base class for A5, Base behaviour of the block-control paragraph and that `word/document.xml` is byte-stable across two identical runs, which A2 relies on.

## Problem

Python `Paragraph.text = value` on a body paragraph accepts a character XML 1.0 cannot carry. The read-only F-X286 investigation (`/private/tmp/s961-f286-remaining-investigation-1`, runs 15 to 20) observed this in all three memory policies. The setter returns, the revision advances, the held paragraph reads `"bad\u0001text"`, and the next `to_bytes` fails at the OPC serializer.

Cause, from source:
- `PyParagraph::set_text` (`crates/rdocx-py/src/paragraph.rs:969-990`) validates the handle and resolves `paragraph_route`. It tries the local cell publisher for non-Related routes, which declines for Body, then calls `ParagraphLocation::edit` (`paragraph.rs:250-260`).
- For `ParagraphLocation::Body` that reaches `rdocx::Paragraph::set_text` (`crates/rdocx/src/paragraph.rs:928`). That method refuses only unbalanced fields and lone move or custom XML range ends (`:2605-2631`) and performs no character check.
- `prepare_word_revision` and `commit_word_revision` then publish the candidate (`paragraph.rs:985-988`).
- `ParagraphLocation::Body(index)` indexes `Document::paragraphs`, which enters block content controls (`crates/rdocx/src/document.rs:39559-39568`). A paragraph one level inside a block control therefore takes the same route.

The sibling routes already refuse:
- Python `add_paragraph` and `insert_paragraph` call `PyDocument::refuse_non_xml_paragraph_text` (`crates/rdocx-py/src/document.rs:20077`, callers `:17895` and `:20098`) before any change. It delegates to Native `preflight_checked_paragraph` (`crates/rdocx/src/document.rs:41622-41630`). The control is `test_checked_body_insertion_index_precedes_namespace_refusal` (`crates/rdocx-py/tests/test_core.py:14546-14563`).
- `Cell.text` refuses inside its first callback.
- Cell paragraphs and Related story paragraphs refuse atomically at checked publication, with an OPC message naming the part, line and column. No existing Python test pins those two refusals (pass 1 D3).

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, lines 147 to 157, "No read or save admits a literal character XML 1.0 cannot carry". The rule says "Fallible free-text entry points refuse earlier, naming the one-based character position."
- `docs/hld/10-bindings-spec.md`, lines 672 to 690, the `Paragraph.text` setter paragraph, and line 4718, the checked insertion order rule ("Insertion bounds precede paragraph XML characters, which precede namespace refusal").
- `docs/hld/14-development-backlog.md`, F-X310.

## Approach

In `PyParagraph::set_text`, after `paragraph_route` succeeds and only when `location` is `ParagraphLocation::Body(_)`, run the character check before the local cell attempt, the candidate clone, the Native edit and the revision:

```rust
if matches!(&location, ParagraphLocation::Body(_)) {
    oxml_core::xml::reject_non_xml_characters("paragraph text", text)
        .map_err(|error| crate::rdocx_to_pyerr(py, rdocx::Error::from(error)))?;
}
```

**Carrier (pass 1 D1).** `oxml_core` is not a direct dependency of rdocx-py today. Neither `rdocx` nor `rdocx-oxml` re-exports its `xml` module. This revision adds `oxml-core = { workspace = true }` to `crates/rdocx-py/Cargo.toml` `[dependencies]`. oxml-core is an internal workspace crate already in rdocx-py's graph through `rdocx` and `oxml-py-support`, which declares the same workspace dependency. So no third-party crate, version or feature is added, and the lockfile changes only rdocx-py's own dependency list. The rdocx to oxml edge is the permitted direction (`CLAUDE.md` layout, HLD 03).

`rdocx::Error::Oxml` wraps `rdocx_oxml::OxmlError`, which is the re-exported `oxml_core` error type (`crates/rdocx-oxml/src/lib.rs:33-35`). `rdocx::Error::from` is therefore the same conversion the `?` in `preflight_checked_paragraph` uses, so the Python class and the message are exactly those `add_paragraph` raises for the same text.

**Rejected carrier.** `PyDocument::refuse_non_xml_paragraph_text` would need its visibility widened. It also always runs Native `refuse_unsavable_body_edit` on valid text, and that namespace probe is cached per Native document (`crates/rdocx/src/document.rs:41516-41524`). A freshly published candidate can therefore recompute the probe over the main part on the next assignment, which adds whole-part work to every valid `Paragraph.text` edit, which runs against the open edit-cost criteria of Issues 437 and 445.

**Error order (pass 1 D2).** After the change, the order on the Body route is:
1. Stale handle, from `validate`, unchanged.
2. Route errors from `paragraph_route`, unchanged.
3. The new character refusal, `XmlError`.
4. The Native `set_text` structural refusals: `RdocxError` for an unbalanced field paragraph or a lone range end.
5. Publication refusals from `prepare_word_revision`.

This is a deliberate order change for inputs that fail both 3 and 4 or both 3 and 5. Example: a paragraph of a multi-paragraph field assigned `"\x01"` raised `RdocxError` at Base and raises `XmlError` after this change. Valid text keeps every existing refusal unchanged. The new order matches the HLD 10:4718 rule that paragraph XML characters precede later structural and namespace refusals. A6 pins it.

Other boundaries:
- `None` stays the empty string, which is valid.
- Cell and Related routes keep their current behaviour and messages.
- The Native `rdocx::Paragraph::set_text` keeps its current Rust contract, including its structural `Result` refusals, and gains no character check. Native callers keep their existing checked routes.
- No new public API, type, module, file or flag. The only manifest change is the internal oxml-core dependency above.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Early refusal of non-XML characters in paragraph text | Python `Paragraph.text` setter, Body route, direct and one level inside a block content control | `oxml_core::xml::reject_non_xml_characters`, the same provider `preflight_checked_paragraph` uses for `add_paragraph` and `insert_paragraph` | Setter result, held paragraph text, held run usability, `to_bytes`, save and reopen |
| Unchanged | `Paragraph.text` Cell and Related routes | Existing checked publication refusal | Refusal class and message family, unchanged bytes |
| Unchanged, inventory only | `Run.text`, `Paragraph.add_run`, `Paragraph.add_hyperlink` on body paragraphs | Their existing publishers | Observed result recorded (A4). Not repaired here |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `Paragraph.text` Body, invalid character | Each sample raises `rdocx.XmlError` whose `str()` equals the `str()` of the error `doc.add_paragraph(sample)` raises on a fresh document (pass 1 N1). Samples: `"\x01"`, `"\x00"`, `"ok\x0b"`, `"\U0001F600\x01"` (an astral prefix, so the character position 2 differs from UTF-16 and byte offsets), `"￾"` and `"￿"` (pass 1 N2). Afterwards `to_bytes()`, the held paragraph text and a held run's `text` are unchanged and usable, and save and reopen succeed | HLD 04:147-157, `oxml-core/src/xml.rs:39-52`, `:391-396` | A1 |
| `Paragraph.text` Body, valid text | Tab, LF, CR, astral and BMP text produce the same saved document XML as the Base wheel for the same edit | Same provider, `is_xml_1_0_character` | A2 |
| Error order | A stale handle raises `StaleElementError` before the character check. A multi-paragraph field paragraph raises `XmlError` for `"\x01"` and still `RdocxError` matching `field` for valid text | `paragraph.rs:970`, `rdocx/src/paragraph.rs:2605-2631`, HLD 10:4718 | A3, A6 |

## Dependency readiness

None. The story touches `crates/rdocx-py/src/paragraph.rs`, `crates/rdocx-py/Cargo.toml`, `Cargo.lock`, `crates/rdocx-py/tests/test_core.py` and HLD 10. F-X298 and F-X286 also edit rdocx-py. Claim it from the current canonical Base and integrate it after merged-tree checks. The edit is local to one setter.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | A direct body paragraph of a new `Document()` with one run, and a body paragraph one level inside a block content control built with `_replace_document_body`. Set `text` to each invalid sample | `XmlError` with exactly the `add_paragraph` message for the same text. Unchanged `to_bytes()`, unchanged held paragraph text, and a held `Run` from before the call still reads its old text without `StaleElementError` (pass 1 S2, which replaces the debug-only serial). Save and reopen succeed | Python installed | `test_body_paragraph_text_refuses_non_xml_characters` in `test_core.py`, beside 14546 | Final installed Python suite |
| A2 | Valid texts: tab, LF, CR, an astral character and plain BMP text | Saved `word/document.xml` digest equal between the Base wheel run and the fixed wheel run, both recorded in the progress file (pass 1 S3) | Python installed | Same test, valid leg | none |
| A3 | Held paragraph made stale by `document.insert_section(0)`, as at `test_core.py:138-141` (pass 1 N3), then `text = "\x01"` | `StaleElementError` as at Base | Python installed | Same test, order leg | none |
| A4 | Body `Run.text`, `add_run`, `add_hyperlink` with `"\x01"` | Observed and recorded, with no assertion change | Python installed | Recorded diagnostic in the progress file | If any accepts and then fails at save, report it to INT as a separate defect |
| A5 | Cell paragraph `text = "\x01"` and Related story paragraph `text = "\x01"` (fixture `_fx286_related_p1`) | Refused with their Base Python class, recorded at the RED run (expected `PackageError` from the OPC message) and then asserted by exact type, with a message matching `holds U\+0001 at line` and not matching `paragraph text holds`. `to_bytes()` unchanged (pass 1 D3, pass 2 N1) | Python installed | New legs in the same test. GREEN on both the Base and fixed wheels, and RED for a route-wide implementation | none |
| A6 | Multi-paragraph field document from `test_core.py:4580-4590` | `"\x01"` raises `XmlError` (Base raised `RdocxError`, which is the declared order change). `"Rewritten"` still raises `RdocxError` matching `field`. Bytes unchanged in both cases | Python installed | Same test, order leg | none |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Direct and block-control Body paragraphs. First, interior and astral-prefixed invalid characters. NUL, U+FFFE and U+FFFF | Refusal with the one-based character position and the `add_paragraph` message | A check keyed on direct paragraphs only (`index_path().len() == 1`), a C0-only check, or a byte or UTF-16 position |
| C2 | Body valid control characters (tab, LF, CR) | Accepted, bytes equal to Base | An over-broad check that rejects every control character |
| C3 | Stale handle and invalid text | Stale error first | A check placed before `validate` |
| C4 | Cell and Related with `"\x01"` | Base message family kept | A route-wide check that changes their messages |
| C5 | Field paragraph with invalid and with valid text | `XmlError`, then `RdocxError` | A check placed after the Native edit, or one that swallows structural refusals |

## Rejected alternatives

- `preflight_checked_paragraph` on the Body route. It would also add a body namespace refusal, which the user's character-only decision excludes.
- Reusing `PyDocument::refuse_non_xml_paragraph_text`. It would widen visibility, and it runs the namespace probe on every valid assignment (see Approach).
- A character check inside `rdocx::Paragraph::set_text`. That would change the Native model contract for every Rust caller.
- Applying the check to every route. That would change the Cell and Related error messages for no atomicity gain.
- Copying the XML character predicate into rdocx-py. That would give the rule two definitions.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `test_body_paragraph_text_refuses_non_xml_characters` against an installed wheel built from the Base, with the wheel hash recorded | RED: A1 and A6 fail because the setter returns. A2 digests recorded. A3 and A5 pass |
| local scoped | regression | Same test against an installed wheel built from the fixed source | GREEN: A1 to A6, and A2 digests equal to the Base run |
| local scoped | regression | `test_checked_body_insertion_index_precedes_namespace_refusal`, `test_paragraph_text_setter_rejects_every_paragraph_of_a_multi_paragraph_field` and `test_paragraph_text_setter_replaces_runs_and_keeps_format_and_comments` | Unchanged |
| local scoped | risk rider | `cargo check -p rdocx-py --all-targets` and strict clippy on rdocx-py | Pass |
| final sprint | risk rider | Complete installed Python suite, WASM check and hash harness in `/verify --full` | Unchanged except the new test |

Test gate: regression.

## HLD impact

- `docs/hld/10-bindings-spec.md`, in the `Paragraph.text` paragraph at lines 672 to 690 (pass 1 N4): body and block-control paragraph assignment refuses a character XML 1.0 cannot carry with `XmlError` before the edit, as `add_paragraph` does. It precedes the unbalanced field and lone range refusals and leaves the document unchanged.

## Risk routing

`.claude/skills/risk-routing.md`, row "WASM or PyO3 bindings" (pass 1 S4): read HLD 10, run `cargo check --target wasm32-unknown-unknown -p rdocx-wasm -p rpptx-wasm` at the final gate (unaffected, since rdocx-py is not in the WASM graph), and keep `--exclude rdocx-py --exclude rpptx-py` on workspace tests. Row "Crate dependency graph": the new rdocx-py to oxml-core edge is the permitted rdocx to oxml direction. No parser, serializer, namespace or layout path changes.

## Hash harness

Unchanged. `scripts/hash_harness.py` does not run rdocx-py, so it gives no evidence for this setter (pass 1 S3). A2 is the byte evidence.

## Implementation checklist

- [ ] RED on an installed wheel built from the Base, with the wheel hash and A2 digests recorded
- [ ] Add the oxml-core workspace dependency and the Body-only character check in `PyParagraph::set_text`
- [ ] GREEN on an installed wheel built from the fixed source, with A2 digests equal
- [ ] A4 inventory recorded
- [ ] HLD 10 sentence
- [ ] Labelled behaviour commit `F-X310, refuse non-XML characters in body Paragraph.text`

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-06 | F-X310 all | Route the defect to a new S96.1 story, character-only, with its own labelled commit | Answered by the user on 2026-11-12 |
