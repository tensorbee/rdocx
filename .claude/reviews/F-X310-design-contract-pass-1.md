# F-X310, design contract, pass 1

**Reviewed**: plan sha256 a720dffde89594be3fe288f922d11edfda4b5dd8aa78d2a53e0ac4273119b3b6, HEAD 4f2eb0e6
**Reviewer**: claude independent design reviewer
**Verdict**: 3 defects, 4 smells, 4 nitpicks

Scope was held to Q-S961-INT-06: a character-only refusal on the body `Paragraph.text` route, its own labelled commit, RED before GREEN. No finding below proposes a namespace refusal or a change to another route.

## Defects

### D1. The approach cannot reach `oxml_core::xml::reject_non_xml_characters`, and the named fallback re-export does not exist

`.claude/plans/F-X310-design.md:30` calls `oxml_core::xml::reject_non_xml_characters` from `PyParagraph::set_text`. `.claude/plans/F-X310-design.md:37` says to use "the existing re-export that `rdocx` provides" if `oxml_core` is not a direct dependency.

- `crates/rdocx-py/Cargo.toml:30-38` has no `oxml-core` dependency. No file under `crates/rdocx-py/src` names `oxml_core`.
- `crates/rdocx/src/lib.rs:121-124` re-exports only `app_properties::AppProperties`, `core_properties::CoreProperties`, `custom_properties::*` and `HalfPoint`, `Length`, `Twips`. There is no `xml` re-export.
- `crates/rdocx-oxml/src/lib.rs:35` re-exports `core_properties`, `error`, `raw_xml` and `units`, not `xml`.
- `crates/oxml-py-support/src/lib.rs` depends on `oxml-core` but re-exports nothing from it.

So the approach as written does not compile, and the fallback names a re-export that is absent. The plan forbids the two obvious repairs (a new dependency at `:37`, new public API at `:37`).

The plan also misses the existing binding carrier. `PyDocument::refuse_non_xml_paragraph_text` at `crates/rdocx-py/src/document.rs:20077-20084` is already a character-only refusal used by `add_paragraph` (`:20098`) and `insert_paragraph` (`:17895`). It calls `preflight_checked_paragraph(None, text)` and discards the `Error::Other` namespace result. It is a private method of `document.rs`, so `paragraph.rs` cannot call it without a visibility change in `document.rs`, which contradicts "touches only `crates/rdocx-py/src/paragraph.rs`" at `:57`. Its `Ok` path also runs `refuse_unsavable_body_edit`, whose first computation after an install scans the main part (`crates/rdocx/src/document.rs:41516-41546`). That is a cost on every valid assignment that the plan's rejected alternative at `:80` does not weigh.

The consumer map at `:43` says the Python `add_paragraph` and `insert_paragraph` reach `reject_non_xml_characters` through `preflight_checked_paragraph`. True natively, but the binding provider those callers actually reach is the `document.rs:20077` helper, and the map should name it.

Required: pick one carrier and record its file list, cost and dependency consequence. Viable choices include (a) making the existing helper `pub(crate)` and accepting the probe cost on valid text, with `document.rs` added to the touched files, or (b) a direct `oxml-core` workspace dependency, which reverses `:37` and needs risk row 26. Remove the nonexistent re-export from `:37`.

### D2. "Error order is unchanged for every input Base already refused" is false, and no A-ID covers the new order

`.claude/plans/F-X310-design.md:33` claims that order is unchanged for all inputs Base already refused. `:36` calls `rdocx::Paragraph::set_text` "infallible".

- `rdocx::Paragraph::set_text` returns `crate::Result<()>` (`crates/rdocx/src/paragraph.rs:928`). Its first statement `RangeAnchors::scan` refuses with `Error::Other` for a paragraph holding part of a multi-paragraph field or one end of a move or custom XML revision range (`crates/rdocx/src/paragraph.rs:2605-2610`, `:2631`). Through `crate::rdocx_to_pyerr` (`crates/rdocx-py/src/lib.rs:131`) that is `RdocxError`. HLD 10 documents it at `docs/hld/10-bindings-spec.md:684-689`.
- At Base that refusal fires at `crates/rdocx-py/src/paragraph.rs:982-984`. The plan places the new check before the edit, as the backlog requires ("before any candidate edit", `docs/hld/14-development-backlog.md:9345`). So a Body paragraph from a multi-paragraph TOC field assigned `"\x01"` changes from `RdocxError` to `XmlError`.
- The same reordering applies to the `prepare_word_revision` refusals that follow the edit, such as `ensure_word_authority` (`crates/rdocx-py/src/document.rs:11326`) and the `ValueError` "checked XML owner has no current physical authority" (`:11397-11399`).

The ordering itself matches the documented native and binding policy that paragraph XML characters precede later refusals (`docs/hld/10-bindings-spec.md:4718`). The defect is that the plan asserts the opposite and gives no test for it. Required: replace `:33` with the actual order (stale handle, then `paragraph_route`, then the character refusal, then the `set_text` structural refusals and checked publication). Correct "infallible" at `:36` to "keeps no character check". Add an order leg with a field-spanning body paragraph: `"\x01"` gives `XmlError`, and valid text still gives the Base `RdocxError` with unchanged bytes. Reflect the order in the HLD 10 sentence.

### D3. The A5 and C4 controls do not exist, so C4 rejects nothing

`.claude/plans/F-X310-design.md:67` names "Existing F-X286 and F-X297 controls, rerun" as the proof that Cell and Related paragraph `text = "\x01"` stay refused with their Base messages. `:76` says C4 rejects "a route-wide change that alters their messages". `:19-20` states those refusals as facts.

No Python test assigns a character XML 1.0 cannot carry to any `Paragraph.text`. The only such inputs in the binding suites are at `crates/rdocx-py/tests/test_core.py:5488`, `:9817`, `:10034`, `:11929`, `:13844`, `:14128`, `:14556-14562` and `crates/rdocx-py/tests/test_formatting_tables.py:2429`, and none of them is a paragraph text setter. The F-X286 controls at `crates/rdocx-py/tests/test_core.py:23390-23465` cover valid text, `None`, `""`, a namespace `replace_xml` and a `TypeError` only. No `fx297` test exists under `crates/rdocx-py/tests`. A route-wide check would turn the Cell and Related `PackageError` OPC messages into `XmlError`, and every named control would still pass.

The source shows those routes do refuse before install. `edit_cell_paragraph` runs `validate_strict_xml_1_0` on the fragment (`crates/rdocx/src/document.rs:38786`), and `edit_story_paragraph` begins at `:38881`. But the class and message are pinned only by the out-of-tree investigation summary. Required: add Cell paragraph and Related paragraph legs to the new test that assert the Base class and message text, unchanged `to_bytes` and held text. They should hold at both RED and GREEN.

## Smells

### S1. Body paragraphs inside a block content control share the route and are untested

`ParagraphLocation::Body(index)` indexes `Document::paragraphs`, which enters block content controls (`crates/rdocx/src/document.rs:39559-39568`, `paragraph_mut` at `:40995-41000`). `paragraph_story_location` gives such a paragraph a two-segment location (`:42079-42098`, `:42126-42130`). It reaches the same `paragraph_mut` edit at `crates/rdocx-py/src/paragraph.rs:255-258` with no character check, so it has the same unsavable outcome. The planned `matches!(location, ParagraphLocation::Body(_))` check covers it. But A1 (`.claude/plans/F-X310-design.md:63`) uses only a direct paragraph of a new `Document()`. An implementation keyed on a direct route, for example `native.index_path().len() == 1`, which is the gate `try_local_cell_paragraph_text` uses at `crates/rdocx-py/src/document.rs:11693`, would pass every planned leg. Add a block-control body paragraph leg to A1 and C1. A control nested two deep already fails at `paragraph_route` through `ParagraphLocation::native` ("paragraph has no checked physical owner", `crates/rdocx-py/src/paragraph.rs:200-203`), so it needs no new leg. `None` cannot bypass the check because it becomes `""` at `crates/rdocx-py/src/paragraph.rs:971`.

### S2. The revision serial is not observable from an installed wheel

`.claude/plans/F-X310-design.md:51`, `:63` and `:88` assert an unchanged or advancing serial. No public Python accessor exposes it. The work and transaction diagnostics are registered only under `cfg(debug_assertions)` (`crates/rdocx-py/src/lib.rs:139-164`), and the investigation read the serial from an instrumented native harness. Name an observable proxy instead. A held `Run` from the paragraph should stay usable after the refusal, because a successful assignment retires earlier runs (`docs/hld/10-bindings-spec.md:5150`, and the Related control at `crates/rdocx-py/tests/test_core.py:23408-23409`). Pair it with `to_bytes` equality and held text. Restate RED at `:88` as "the setter returns without `XmlError`".

### S3. The A2 evidence and the hash-harness rationale do not observe this setter

A2 (`.claude/plans/F-X310-design.md:64`) promises "bytes equal to the Base result" with final gate "Hash harness unchanged". `scripts/hash_harness.py:2-9` and `:27-35` regenerate seven Rust example samples and never run the Python binding. So the harness cannot observe `Paragraph.text` either way, and `:105` gives the wrong reason for "unchanged". The local test has no Base oracle at run time. Pin concrete expectations for the valid leg, such as `w:tab` for tab and `w:br` for LF and CR (`docs/hld/10-bindings-spec.md:676-677`), text read-back and save and reopen. Restate the harness rationale as "the harness does not exercise rdocx-py".

### S4. Risk routing says none, but the diff edits PyO3 bindings

`.claude/plans/F-X310-design.md:101` routes no risk. The change edits `crates/rdocx-py/src`, which triggers `.claude/skills/risk-routing.md:29` (WASM or PyO3 bindings: the wasm check and the `--exclude rdocx-py --exclude rpptx-py` rule). If D1 is resolved by a new dependency edge, `.claude/skills/risk-routing.md:26` applies too.

## Nitpicks

### N1. "Exact message" is not the string Python raises

`.claude/plans/F-X310-design.md:30` and `:63` give the message as `paragraph text holds U+0001 at character N, ...`. The raised string is `OXML parsing error: invalid value: paragraph text holds U+0001 at character 1, a character XML 1.0 cannot carry` (`crates/rdocx/src/error.rs:10-11`, `crates/oxml-core/src/error.rs:22-23`, `crates/rdocx-py/src/lib.rs:133`). The backlog requires "the existing add_paragraph character message" (`docs/hld/14-development-backlog.md:9345`). The strongest discriminator is `str(error)` equal to the `add_paragraph` error for the same text.

### N2. The position samples do not tell scalar, UTF-16 and byte offsets apart

C1 (`.claude/plans/F-X310-design.md:73`) claims to reject a misreported position, but every sample at `:51` is ASCII-prefixed, so byte, UTF-16 and scalar positions agree. Add an astral-prefixed sample such as `"\U0001F600\x01"` (character 2). Add `"\x00"` as well. Lone surrogates never reach the check because PyO3 `&str` extraction refuses them before `validate`, and the plan could note that as a boundary.

### N3. The A3 stale setup is unnamed

`.claude/plans/F-X310-design.md:65` says "made stale by another edit". Name the operation, for example `document.insert_section(0)` as at `crates/rdocx-py/tests/test_core.py:138-141`, or `remove_content` as at `:459-466`.

### N4. HLD impact does not locate the sentence or its order

`.claude/plans/F-X310-design.md:97` should place the sentence in the `Paragraph.text` paragraph at `docs/hld/10-bindings-spec.md:672-690`. It should also state that the character refusal precedes the two `RdocxError` rejections described there (see D2). HLD 04 needs no change because its rule (`docs/hld/04-opc-and-packaging.md:147-158`) already requires the early refusal.

## Verified facts

- `PyParagraph::set_text` spans `crates/rdocx-py/src/paragraph.rs:968-991`, in this order: `validate` (`:970`), `None` to `""` (`:971`), `paragraph_route` (`:973-975`), the non-Related local cell attempt (`:976-980`), the candidate clone and edit (`:981-984`), then `prepare_word_revision` and `commit_word_revision` (`:985-988`). The plan's citations are accurate within one line.
- `ParagraphLocation::edit` (`crates/rdocx-py/src/paragraph.rs:250-271`) sends `Body` to `paragraph_mut`, `Cell` to `edit_cell_paragraph` and `Related` to `edit_story_paragraph`. `paragraph_location` maps a path without row and cell to `Body` (`:303`).
- `preflight_checked_paragraph` is at `crates/rdocx/src/document.rs:41622-41630`. It checks the index, then `reject_non_xml_characters("paragraph text", text)`, then `refuse_unsavable_body_edit`.
- `reject_non_xml_characters` is at `crates/oxml-core/src/xml.rs:39-52`. It returns `OxmlError::InvalidValue` with a one-based scalar position. `is_xml_1_0_character` at `:391-396` admits tab, LF, CR, U+0020 to U+D7FF, U+E000 to U+FFFD and U+10000 to U+10FFFF, so C0 controls, U+FFFE and U+FFFF are refused.
- `XmlError` is the correct class. `rdocx::Error::Oxml` wraps `rdocx_oxml::OxmlError` (`crates/rdocx/src/error.rs:10-11`), which is the `oxml_core` error re-exported at `crates/rdocx-oxml/src/lib.rs:33-35`, and `rdocx_to_pyerr` maps `Oxml` to `"XmlError"` (`crates/rdocx-py/src/lib.rs:123`).
- The control `test_checked_body_insertion_index_precedes_namespace_refusal` is at `crates/rdocx-py/tests/test_core.py:14546-14563` and expects `rdocx.XmlError` matching `paragraph text` for `insert_paragraph` and `add_paragraph`.
- HLD 04 at `docs/hld/04-opc-and-packaging.md:147-158` states the rule, and the quoted sentence is at `:156-157`.
- `rdocx::Paragraph::set_text` (`crates/rdocx/src/paragraph.rs:928`) performs no character check, as the plan says.
- The only binding caller of `rdocx::Paragraph::set_text` on this route is `crates/rdocx-py/src/paragraph.rs:983`. The other is the local cell path at `crates/rdocx-py/src/document.rs:11727`, which the Body route never takes for a direct paragraph. No other Python entry reaches the Body text edit.
- Test placement beside `:14546` in `test_core.py` adds no test file, which matches the backlog "existing carrier" rule.
- `ParagraphText` publication for an indexed owner exists (`crates/rdocx-py/src/document.rs:11364-11367`).
- Canonical product source at 4f2eb0e6 has `paragraph.rs` last changed by 0d3b0698, as the plan states.

## Not completed

- No build or test was run, per the task. Runtime classes and messages for the Cell and Related refusals were inferred from source and from `/private/tmp/s961-f286-remaining-investigation-1/SUMMARY.txt`, not executed.
- The plan's claim at `.claude/plans/F-X310-design.md:19` that `Cell.text` "refuses inside its first callback" was not traced.
- The A4 inventory routes (`Run.text`, `add_run`, `add_hyperlink`) were not traced, because the plan only records them.
- The investigation's run numbering (runs 15 to 20) was not cross-checked against its files.
