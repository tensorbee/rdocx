# F-X310, design contract, pass 2

**Reviewed**: plan sha256 e045e4ce02439036f9d6df95d138b3e58e87c59cca63007674919535b8f5f75f (revision 2), HEAD 4f2eb0e6
**Reviewer**: claude independent design reviewer
**Verdict**: 0 defects, 0 smells, 3 nitpicks

Scope was held to Q-S961-INT-06: a character-only refusal on the body `Paragraph.text` route, its own labelled commit, RED before GREEN.

## Pass 1 disposition

| ID | Status | Evidence |
|---|---|---|
| D1 | Closed | `.claude/plans/F-X310-design.md:43` adds `oxml-core = { workspace = true }` to rdocx-py. The workspace entry exists (`Cargo.toml:55`), `crates/oxml-py-support/Cargo.toml:19` declares the same dependency, and rdocx to oxml is the permitted direction. `rdocx::Error::from` is reachable: `oxml_core::OxmlError` is `oxml_core::error::OxmlError` (`crates/oxml-core/src/lib.rs:6`, `:13`), `rdocx-oxml` re-exports that `error` module and its `OxmlError` (`crates/rdocx-oxml/src/lib.rs:33-35`, with no local `error` module), and `rdocx::Error::Oxml` is `#[from] rdocx_oxml::OxmlError` (`crates/rdocx/src/error.rs:10-11`). The rejected helper and its probe cost are recorded at `:47` and `:108` |
| D2 | Closed | `:49-56` states the five-step order and the declared change. `:61` drops "infallible". A6 at `:93` and C5 at `:103` pin it with the field fixture at `crates/rdocx-py/tests/test_core.py:4580-4602`. At Base that fixture raises plain `RdocxError` matching `field`, so `pytest.raises(rdocx.XmlError)` is a real RED |
| D3 | Closed | A5 at `:92` adds new Cell and Related legs that must be GREEN on both wheels, with a message regex that rejects a route-wide check. See N1 below for the unnamed class |
| S1 | Closed | A1 at `:88` and C1 at `:99` add a paragraph one level inside a block control. `doc.paragraphs` captures `PathSeg::Body(0), PathSeg::Para(index)` (`crates/rdocx-py/src/paragraph.rs:1193`) over `Document::paragraphs`, which enters block controls, and `crates/rdocx-py/tests/test_core.py:2111-2118` already reaches such a paragraph through `_replace_document_body` |
| S2 | Closed | A1 at `:88` replaces the serial with a held `Run`. At Base a successful body assignment makes an earlier run stale (`crates/rdocx-py/tests/test_core.py:4549-4556`), so a run that stays readable proves nothing was published |
| S3 | Closed | A2 at `:89` uses `word/document.xml` digests recorded from the Base and fixed wheels. `:135` gives the correct harness reason |
| S4 | Closed | `:131` routes rows 29 and 26 of `.claude/skills/risk-routing.md`. `:120-121` add the rdocx-py check, clippy and the WASM gate |
| N1 | Closed | `:76` and `:88` require `str()` equality with the `add_paragraph` error for the same text |
| N2 | Closed | `:76` adds `"\x00"` and `"\U0001F600\x01"`, and C1 at `:99` names byte and UTF-16 positions as rejected implementations |
| N3 | Closed | A3 at `:90` names `document.insert_section(0)` as at `crates/rdocx-py/tests/test_core.py:138-141` |
| N4 | Closed | `:127` places the sentence in HLD 10 at 672 to 690 and states its order relative to the field and range refusals |

## Defects

None.

## Smells

None.

## Nitpicks

### N1. A5 names neither its Base class nor an exact-type assertion

A5 (`.claude/plans/F-X310-design.md:92`) says "Refused with their Base class" without naming the class. `XmlError` and `PackageError` both subclass `RdocxError` (`crates/rdocx-py/python/rdocx/__init__.py:13-21`). So `pytest.raises(rdocx.RdocxError, ...)` would also accept a route-wide `XmlError`, and the message regex would be the only discriminator. The message shape in the investigation, `OPC package error: ... holds U+0001 at line 1, column 876`, is the `oxml_opc` text (`crates/oxml-opc/src/error.rs:37`). `rdocx_to_pyerr` maps `rdocx::Error::Opc` to `PackageError` (`crates/rdocx-py/src/lib.rs:119-122`). But that run used an instrumented native harness, which printed `RuntimeError`, so the Python class at Base is unexecuted. Name the expected class, confirm it on the Base wheel, and assert `type(error) is` that class.

### N2. The conversion escape hatch at `:45` can be removed

`.claude/plans/F-X310-design.md:45` allows "the narrowest existing conversion path" if `rdocx::Error::from` is unreachable. The D1 evidence above shows that the plain `From` compiles, so the escape hatch only leaves the contract open. Delete the conditional sentence.

### N3. "Exactly what Issues 437 and 445 track" is an unverified characterization

`.claude/plans/F-X310-design.md:47` says the namespace probe cost is "exactly what Issues 437 and 445 track". The repository records those issues as carrying open performance and memory criteria (`docs/sprints/BACKLOG.md:979`, `docs/sprints/CURRENT_SPRINT.md:60`), not this specific probe. Say "the kind of per-edit whole-part work Issues 437 and 445 track", or drop the reference. The rejection stands on the cost argument alone.

## Verified facts

- `crates/rdocx-py/tests/test_core.py:4533` is `test_paragraph_text_setter_replaces_runs_and_keeps_format_and_comments`, `:4580` is `test_paragraph_text_setter_rejects_every_paragraph_of_a_multi_paragraph_field`, `:757` is `_replace_document_body`, and `:23367` and `:23382` are `_fx286_related_p1` and `_fx286_related_item`. All exist as the test plan at `.claude/plans/F-X310-design.md:119` and A5 and A6 name them.
- The A6 fixture at `crates/rdocx-py/tests/test_core.py:4583-4592` holds a three-paragraph TOC field. Every held paragraph refuses `"Rewritten"` with `RdocxError` matching `field` and unchanged bytes (`:4598-4602`). The route succeeds for those paragraphs, because Base fails inside `set_text`, so the new check placed after `paragraph_route` reaches them.
- The planned snippet at `:36-41` sits after `paragraph_route` (`crates/rdocx-py/src/paragraph.rs:973-975`) and before the local cell attempt (`:976`), the clone (`:981`) and the edit (`:982-984`). That satisfies the backlog's "before any candidate edit or revision" (`docs/hld/14-development-backlog.md:9345`).
- `docs/hld/10-bindings-spec.md:4718` holds the cited order rule.
- Correction to pass 1 D3: `validate_strict_xml_1_0` in `edit_cell_paragraph` (`crates/rdocx/src/document.rs:38786`) is a local-qualification gate that declines to the general path. It is not the refusal itself. The refusal surfaces later with the OPC message. Revision 2 does not rely on the pass 1 wording, so no plan change follows.

## Not completed

- No build or test was run, per the task. The Base class and message for the Cell and Related refusals (A5) and the Base behaviour of the block-control leg remain unexecuted until the RED run.
- Whether `word/document.xml` is byte-deterministic across two process runs, which A2 depends on, was not executed. Nothing in the source suggests otherwise.
- `Cell.text` "refuses inside its first callback" (`.claude/plans/F-X310-design.md:23`) and the A4 inventory routes were not traced.
