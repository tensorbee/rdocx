# F-X313, microscope, pass 1

**Reviewed**: `git diff 9dddb9f1` in the worker `work/f-x313-claude`, uncommitted, sha256 10c0197a (byte-equal to `/private/tmp/s961-f313-impl-1/F-X313.patch`). 7 files, 584 insertions, 34 deletions: `crates/rdocx-py/src/paragraph.rs` (+16 -1), `crates/rdocx/src/document.rs` (+234), `crates/rdocx/src/html.rs` (+31), `crates/rdocx-py/tests/test_core.py` (+314), HLD 04, 10 and 14. Contract: `.claude/plans/F-X313-design.md` revision 3 (approved), with design contract passes 1 and 2. Default aspects, independent reviewer, not the author.
**Verdict**: 0 defects, 0 smells, 2 nitpicks

## Defects

None.

## Smells

None.

## Nitpicks

- `.claude/plans/F-X313-design.md:200`, test matrix row C7 says P4 is the wrong implementation `already_refusing` rejects ("an edit that changes a shared admission or the error mapping"). But P4 as the test plan defines it (`:221`) and as `make_mutants.py` builds it only remaps the two new binding arms (`MUTANT-p4.diff`). So `already_refusing` stays GREEN under P4 (`RUNS.json` pytest `mutant-p4`), and no mutant shows that A4 rejects a shared mapping change. A4 is a control GREEN on both wheels, so nothing is unproven for this story. The plan's C7 attribution is loose wording.
- `crates/rdocx/src/document.rs:77789`, A7 runs its legs in sequence, so the predecessor and H1 only observe the first leg, the Markdown link (`native-base-new.log` and `native-mutant-h1.log` panic at the link writer before `from_html_with_options` at `:77814` runs). The plan's H1 row names "Markdown and HTML link legs". The HTML leg uses the same `html.rs:4147` call site, and Python `importers` fails under H1. The Native numbering-instance legs are likewise first observed only through Python `numbering_ids` under H4. The risk is low, and recording it is enough.

## Not found

**Correctness (binding).** `crates/rdocx-py/src/paragraph.rs:614-628`. The two new arms replace the old `_ =>` arm at the exact point where the panic fired. That is after `validate`, the `anchor`, missing `url` and `#` refusals in `add_hyperlink` (`:1092-1110`) and after the `location.read` route read (`:603-605`). It is before the tooltip refusal inside `location.edit`, the two-level `location.native` refusal, the F-X310 and F-X311 Body checks, and publication. The Related arm is unchanged. The guard uses `oxml_core::xml::is_xml_1_0_character`, the same predicate `reject_non_xml_characters` uses (`crates/oxml-core/src/xml.rs:39-52`, `:391-396`), so a URL takes the checked arm exactly when `try_add_hyperlink_relationship` would accept its characters. The probe runs `try_add_hyperlink_relationship("")` on `candidate.clone_for_staging()`. `clone_for_staging` (`document.rs:26515`) deep-clones `identifiers` and `package` and makes fresh layout mutexes. `stage_hyperlink_relationship` and `finish_staged_candidate` touch only the clone. The admission (`add_external_relationship_checked`, `reserve_relationship_id_checked`, `ensure_relationship_capacity`) reads only the owner, never the target. So the probe result equals the real staging admission, and the real candidate is untouched. P3 (probe on the real candidate) moves the A3 line from 7 to 8, which confirms that the shipped probe does not mutate the real candidate. `ParagraphLocation` has exactly three variants (`paragraph.rs:163-172`), so `_` covers Body and Cell only.

**Correctness (Native helpers).** `stage_embedded_image` (`document.rs:42991`) and `stage_list_definition` (`:45345`) are the old bodies with `?` in place of each `.expect`. `stage_list_definition` keeps both sentinels as `Ok(0)`, the invalid-level return and the graph-failure return. It keeps the unreachable `merge_list_level(...).expect` unchanged and returns `Ok(num_id)`. `embed_image` (`:42986`) keeps its exact `.expect` text, so its payload is unchanged (A8 asserts it, `native-fixed-new.log`). `add_list_definition` (`:45340`) has the single accepted text (A10). `stage_hyperlink_relationship` (`:43197`) changes visibility only. The doc comments stay on the public facades. `rg` finds no other reference to the two retired `add_list_definition` texts. `document.rs:46066` is `set_list_level`'s own `.expect`, out of scope as the plan states.

**Importer sites.** `crates/rdocx/src/html.rs:3333`, `:3973`, `:4147` switch with `?`. In `list_definition` the nine-level refusal still precedes allocation, and the `start` and `reversed` diagnostics and the `set_list_level` refusal still follow it. The image site keeps the `embedded_images` cache, and the story branch is unchanged. In the link site, the story branch and the `hyperlink_ids` dedupe are unchanged. No other error was reordered. Production callers of the infallible writers outside tests are now only `odt.rs:3611`, `:3885` and `rtf.rs:2309`, `:2316`, `:2349` (fresh documents, excluded by the plan), and the binding's unchecked staging after the probe.

**Error classes.** `Error::Other` maps to `RdocxError` (`crates/rdocx-py/src/lib.rs:131`) with the bare message. Every new assertion checks `type(error) is rdocx.RdocxError` and the exact `str()`. P4 fails `exhausted_links` and `exhausted_order` by exact type.

**Public API.** No new `pub` item, no signature change, no stub or `__all__` change. The three helpers are `pub(crate)`, and `stage_embedded_image` has the F-X315 signature.

**Contract and acceptance.** A1 to A10 each have a carrier. A1 `exhausted_links` (`test_core.py:15390`, four placements, held text and run count before and after, bytes). A2 `exhausted_order` (stale, `anchor=`, tooltip, text, bad URL on the body, the cell steps, both URLs on the two-level control). A3 `cell_message`. A4 `already_refusing` (all fourteen rows of the plan). A5 `importers` and `numbering_ids` (Document and path templates, `open_markdown`, image, `ul` after body, cell and header, `ol` after body, path bytes and template bytes). A6 `valid_parity`. A7, A8 and A10 at `document.rs:77789`, `:77852`, `:77933`. A9 is `logs/a9-compare.json`, with exactly 24 rows changed, every one a panic row, from `PanicException` to the planned `RdocxError`, bytes unchanged, and every other key equal. The A4 story-owner seeding and the HLD 10 sentence placement after F-X312's sentence are recorded deviations and do not weaken any assertion. My own read-only probes on the installed wheels agree. Exhausted cell with a bad URL and a bad tooltip, exhausted body with a bad URL and bad text, a tab-only URL, and Markdown with a list before a link all raise the planned `RdocxError` with bytes unchanged on the fixed wheel and `PanicException` on Base. The non-exhausted cell tooltip refusal and a valid body link are unchanged.

**Discrimination and provenance.**
- Predecessor RED: `logs/fx313-base-r3.log` shows four legs failing with `PanicException` and the three recorded payloads. `native-base-new.log` exits 101, with A7 panicking at `document.rs:43177`, A10 failing on the old text, and A8 passing.
- Fixed GREEN: 7 of 7 Python legs and 3 of 3 Native tests. The A8 digests (aa2cc3b6, 7b1d7268, 7197691b) are equal on both.
- Each of the twelve mutant trees differs from the current worker `crates/` only by its `MUTANT-<m>.diff`. I compared content lines, and everything outside `crates/` is identical apart from the untracked `samples/` and `.claude/scratch`.
- `base` equals `base-pristine` plus additions only, in `document.rs` and `test_core.py`. Its `test_core.py` is byte-equal to the worker's, and its Native tests equal the worker's apart from whitespace.
- Mutant outcomes match the plan:
  - P2 fails `exhausted_order`.
  - P3 fails `cell_message`, line 7 to 8.
  - P4 fails `exhausted_links`.
  - P5 fails `exhausted_links` and `exhausted_order`, both on the cell legs.
  - H1 fails A7 and `importers`.
  - H2 fails only `url_importers` (U+FFFF `XmlError`).
  - H3 fails A7 and `importers`.
  - H4 fails A7, `importers` and `numbering_ids`.
  - H5 and H6 fail A8 with their own `Err` texts.
  - H7 fails A10.
- No P mutant touches `importers`, `numbering_ids` or `valid_parity`, and no H mutant touches the three binding legs.
- The writer's extra failures are consistent with the plan. P1 also fails `exhausted_order` (bad URL `XmlError` before exhaustion, C2) and `cell_message` (`XmlError` in place of `PackageError`, C3). P4 also fails `exhausted_order`, because A2 asserts the exact type.
- Build provenance: every wheel and Native run used its own `CARGO_TARGET_DIR`. All fourteen installed `_rdocx.abi3.so` files equal their wheel members (Base cbb6689e, fixed 44c4e47e). The wheel sha256 values are d2f1f38d (Base) and be586de6 (fixed). The `source-build-fixed.json` key file hashes equal the current worker files.

**Re-pin.** 9232dd83 (F-X312) and 49753f76 are ancestors of Base 9dddb9f1. The Base wheel writes a tab URL as `&#9;` (read-only probe), so the A6 digests were recorded after F-X312. A3 is still `line 7, column 140` on Base (`cell_message` is GREEN in `fx313-base-r3`). `a6-base.txt` and `a6-fixed.txt` are byte-identical (49c8acfd, 129 lines), and the tab, LF and CR digests ed173774, efd562ff and 3ae50ee9 appear on every placement.

**Hash harness.** `harness-base-deltas.txt` (pristine Base, own target) and `harness-fixed-deltas.txt` are byte-identical (e06f194b). Both list 20 `pdf/*` or `page1.png` keys and no DOCX part. I confirmed the 35 generated samples are byte-identical between `base-pristine/samples` and the worker's `samples/`. No F-X313 delta.

**HLD text.** HLD 04 (`docs/hld/04-opc-and-packaging.md:1258-1262`), HLD 10 story links (`docs/hld/10-bindings-spec.md:1832-1837`), HLD 10 import (`:2142-2147`) and HLD 14 (`docs/hld/14-development-backlog.md:9377`, `:9381`) match the plan's HLD impact text word for word and are true to source. `prose_check.py` reports 0 violations.

**Panics.** No new `unwrap`, `expect`, indexing or arithmetic on untrusted input in product code. The remaining `.expect`s are the documented infallible facades.

**OOXML.** No parser or serializer change. Success bytes are unchanged (A6, A8, samples).

**Structure.** No new trait, generic, module, file, crate or flag. The two wrappers carry the `.expect` policy, the same shape F-X311 approved for `add_hyperlink_relationship`.

**Adjacent regressions.** The F-X311 seven legs, the F-X310 thirteen legs, the F-X312 six legs and the two named controls all pass with identical per-case outcomes on both wheels (`controls-base-r2`, `controls-fixed-r2`). Native controls (5) and the `html` filter (39) pass on both.
