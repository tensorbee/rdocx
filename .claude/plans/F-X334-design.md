# F-X334, Write field results without a redundant run-level w namespace

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X320
**Test gate**: regression

Revision 4 of 2026-11-14, continued by the Codex INT from custody draft revision 3. It answers design contract pass 2 (`DESIGN/F-X334-design-contract-pass-2.md`, sha256 b35bd79b, 1 defect, 2 smells, 2 nitpicks) and the INT's rulings on it. Revision 2 is kept as `DESIGN/F-X334-design.rev2.md` (sha256 e61c2726) with its pass 1 finding table, and revision 1 as `F-X334-design.rev1.md` (34f4990f). Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f334-design-1` (`DESIGN`). Earlier evidence keeps its names, and revision 3 evidence carries `r3` in its name.

| Finding | Where answered | How |
|---|---|---|
| D1 | Approach 1, A20, A13, C21, M19 | `namespace_scopes_at` adds `story_xml_source_displacement` to the reader position, as `story_namespace_scope_at` does, so offsets are physical byte offsets in a part that starts with a byte order mark. Legs BOM-B1, BOM-B4 and BOMH-H1, each `w` and `ns0`, save where revision 2 refused. Mutant M19 drops the displacement and fails exactly those six legs |
| S1 | Approach 1, Dependency readiness, A6, A7, A13, A14 | The Base is canonical plus F-X320's pass 2 worker diff (52f5eb25), so the composition is measured. F-X334 adds no merge helper of its own: it passes `&WRITER_ROOT_WORD` to F-X320's `with_writer_root_guarantee`, `writer_root_guarantee` and `declare_writer_root_bindings`, which gain a binding-list parameter. F-X320's D1 displacement inside `declare_writer_root_bindings` covers F-X334's six main-part publication points (BOM-B1 and BOM-B4 `ns0` declare `w` on a BOM root). F-X320's callers are named by function. F-X320's S2 moved G1 `ns0`, G2 `ns0`, X5 and the A14 tallies, measured here and listed for re-pinning at claim |
| S2 | Problem 1, A21, A18, C3, M3, Semver | Legs FW-B1, FW-B4, FW-T2, FW-T3, FW-T4 and FW-G2 use a main-part root that binds `w` to a foreign namespace. The every-part scan now also reports `foreign`, each name whose conventional prefix resolves to a namespace other than its OOXML one. The predecessor saves FW-B1 and FW-B4 with 8 and 14 `w:` names in the foreign namespace, which revision 3 fixes and claims. M3 now fails in this main part as well as in related parts. C3 is corrected |
| N1 | Pins, Dependency readiness | F-X329 is integrated (615790ca, 9eeeec64). Citations are given at af972ce0 as before, and the plan records the drift to the current tree, +72 lines for every `field.rs` site |
| N2 | Approach 1 | `declare_writer_root_bindings` declares a binding when the part's bytes contain the prefix as a name token, a raw byte search. The wording says so. The check stays F-X320's, unchanged, because an unused root declaration is harmless and tightening it belongs to F-X320 |
| Outside 1 | Findings outside scope | BOM main parts and styles parts refused by `rebuild_toc`, `rebuild_generated_tables` and the Bibliography style insertion are F-X343, registered after F-X334 (BOM-T4 is the control) |
| Outside 2 | Findings outside scope | The model writer redeclaring `xmlns:w` on TOC `w:tabs` and `xmlns:ns0` on TOC raw runs after a later edit is folded into F-X342 |

Design evidence pins, historical: F-X320 is integrated at 2523a3af and provider-completed at 353320b4. Current ordinary source at canonical fdc62711 is identical to 2523a3af under crates, manifests, lockfile, toolchain and Cargo configuration. The design Base is field.rs 1a57d36f, bibliography.rs 50fcb0f4, document.rs 070bdd12 and regression_test.rs 4c36361e. The prototype on that Base is field.rs 31e77a05, bibliography.rs b6ff6755 and document.rs dd964f21. Those are the independent pass 3 source identities, not the earlier F-X320 worker-diff identities.

The complete independent continuation records 358-input source manifests and identified artifacts in /private/tmp/s961-f334-codex-c3. Its Base/prototype lib coverage combines explicit default partial runs, corrected pinned-Poppler executions and the missing deterministic case on matching opt-level1 builds. Together all 1,231 lib cases are covered, with 1,218 passing and 13 ignored. Both whole regression commands actually pass 2,533 tests with seven ignored, all 2,540 per-test outcomes equal. These observations do not claim one successful whole default-profile lib command or a new Word session.

Historical revision 3 pins and runs, retained without relabelling: Pins: canonical `sprint/s96.1` at eb11c8e2 (34416ebc or later, as the INT asked). Since 9eeeec64 it changed no crate source, and 9eeeec64 integrates F-X329: `field.rs` 1a57d36f, `bibliography.rs` 50fcb0f4, `document.rs` 5b8af2cb, `template.rs` 614b5f96, `integration_test.rs` a7e7bc87, `regression_test.rs` 995e5b2f (sha256 prefixes, `DESIGN/logs/r3-pins.txt`). The design Base is canonical plus F-X320's pass 2 worker diff, `s961-f320-impl-1/pass2/F-X320-impl.diff` (52f5eb25, on Base 615790ca, applied with `git apply`, no conflict): `document.rs` e2de7aa4, `comments.rs` 793ce2d3, `integration_test.rs` b8040f09, `regression_test.rs` 4c36361e, `field.rs` and `bibliography.rs` canonical. Citations of `field.rs` and `bibliography.rs` below are given at af972ce0, as in revisions 1 and 2. In the current tree every `field.rs` site is 72 lines later (`xml_fragment_with_namespaces` `:9507` is `:9579`, `update_bibliography_caches` `:31278` is `:31350`), and `bibliography.rs` is unchanged. `document.rs` citations are lines of this Base. The revision 3 prototype is `DESIGN/proto/field.f334r3.rs` (31e77a05, product and all four re-pinned tests), `bibliography.f334r3.rs` (b6ff6755, unchanged from revision 2) and `document.f334r3.rs` (f0a18e04), diff `DESIGN/proto/f334r3-proto.diff` (80e9ccb2, 433 added and 113 removed lines against this Base). The probe, mutant and whole runs used `document.rs` dfd3f0b0 (`document.f334r3.prefmt.rs`, diff `f334r3-proto.prefmt.diff` 4c063c4b), which differs only in the line breaks of one call in `insert_story_fragment` that `cargo fmt` rewraps (`DESIGN/logs/r3-document-fmt.diff`, whitespace-only), and the change from revision 2 composed onto 9eeeec64 `f334r2-to-r3-field.diff` (6f1b6882). All runs used `git archive eb11c8e2` exports under `/private/tmp/s961-f334-r3-*`, each with its own `CARGO_TARGET_DIR`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` and the pinned oracle bin first on `PATH`, removed with `rm -r` afterwards (`DESIGN/logs/r3-cleanup.txt`).

## Problem

Field result publishers in `crates/rdocx/src/field.rs` and `bibliography.rs` build each regenerated run, paragraph, property particle, bookmark marker or style with its own `xmlns:w`, either through `xml_fragment_with_namespaces` (`field.rs:9507-9559`) or as a literal `xmlns:w=\"{W_NS}\"` string, and splice it into a part whose ancestors already bind `w`. The XML stays valid and its meaning is unchanged, but Word never writes these declarations. Five further faults share the cause, because no publisher asks what its splice position already binds:

1. `xml_fragment_with_namespaces` declares only on the first start tag. A multi-run citation cache (`:31542`) or first bibliography entry (`:31427`) leaves every later run with an unbound `w` in a part whose root binds the Word namespace under another prefix (`ns0` below), so `update_bibliography` refuses with `invalid citation cache XML: InvalidNamespace("unbound namespace prefix w")`. Where the root binds `w` to a foreign namespace, which HLD 04 supports, the same runs bind silently to that namespace: the predecessor saves FW-B1 and FW-B4 with 8 and 14 `w:` names outside WordprocessingML and reports success.
2. The generic TOC rebuild places `render_toc_entries` paragraphs as bare `<w:p>` (`dynamic_toc_replacement`, `:13309-13346`), unbound in such a part, and `rebuild_toc` refuses with `table of contents page target _Toc1 was not resolved`.
3. The one-paragraph bibliography end boundary (`:31476-31490`) declares every binding of the story wrapper's root, including the synthetic `xmlns:generatedWord`, which then appears in the saved part.
4. The story wrapper (`generated_story_inventory`, `field.rs:28829`) declares the scope that `generated_table_story_sources` reads with `story_namespace_scope_at` at the story's first item (Base `document.rs:33577`), which includes that item's own declarations. A scope read from `story.xml`, `span.start_paragraph_namespaces` included, therefore overstates the ancestors of anything after the first item. Two published paths read it: the bibliography end boundary (mutant M2) and the first-paragraph property merge, `bibliography_first_paragraph_properties` (`:31392`, mutant M15).
5. `ensure_bibliography_style` (`bibliography.rs:16143-16219`) inserts the literal `<w:style xmlns:w=... w:styleId="Bibliography">` into `styles.xml`, whose root binds `w`. Revision 1's probe scanned only story parts and missed it.

Observed on the Base by the probe `DESIGN/probes/fx334_probe.rs`, run as an example of the Base export (`DESIGN/logs/r3-base-probe.log`, 50 legs). Each leg saves, reopens and scans every XML part of the package for redundant declarations (a declaration below the root whose prefix and namespace equal the binding the element already inherits), for unresolved prefixes, element, attribute and `mc` token alike, F-X320's `unresolved` method, and, new in revision 3, for `foreign` names, each element or attribute name whose conventional prefix (`w`, `r`, `b`, `mc`, `wp`) resolves to a namespace other than its OOXML one. Legs suffixed `ns0` bind the Word namespace only as `ns0` on the root. BOM legs start the part with a UTF-8 byte order mark and an XML declaration. FW legs use the main-part root `<ns0:document xmlns:ns0=... xmlns:w="urn:fx334:foreign">`.

| Leg | Route | Base |
|---|---|---|
| T1 | `insert_toc` then `rebuild_toc` | 1877 f495a975, clean |
| T2 | `rebuild_toc` on a producer TOC whose begin and end paragraphs are `TOC1` entries | 2956 51354b19, 18 redundant: `w:tabs`, `w:hyperlink`, `w:r`, `w:fldSimple`, a new `w:p` and six bookmark markers |
| T3 | simple heading TOC `fldSimple`, converted and rebuilt | 3242 e50bffba, 22 redundant |
| T4 | generic TOC with a separate end paragraph | 2126 f0390f32, 6 redundant bookmark markers. `ns0`: refuses, page target not resolved |
| T5 | generic TOC whose end paragraph is a heading, so its bookmark start is an end boundary start | 2703 55fac097, 8 redundant. `ns0`: refuses, page target not resolved |
| G1 | complex `TOC \h \c "Figure"`, `rebuild_generated_tables` | 2691 d137a687, 2 redundant `w:p`. `ns0` 2876 f87e8327, 2 |
| G2, G3, G5 | simple table of figures, normalized and rebuilt. G3's field and G5's paragraph declare their own bindings | 2945 fdcce72f (G2, G3) and 2970 8e1b761b (G5), 6 redundant each |
| B1 | two complex citations, one with `\m` | 1106 c599c8f0, 2 redundant. `ns0`: refuses, unbound `w` |
| B2 | citation with `\* MERGEFORMAT`, IEEE | 549 10a831fe, 1 redundant |
| B3 | one-paragraph complex `BIBLIOGRAPHY` | 1678 0878796f, 4 redundant and `xmlns:generatedWord` on the end paragraph. `styles.xml` 6726 5d45053a, one redundant `w:style xmlns:w`. `ns0`: refuses |
| B4 | two-paragraph `BIBLIOGRAPHY` whose first paragraph has its own `w:pPr` | 1639 99d46734, 5 redundant (`w:pStyle`, `w:ind`, `w:rPr`, `w:r`, `w:p`), `styles.xml` as B3. `ns0`: refuses |
| B5 | B3 whose paragraph declares `xmlns:x` used by the trailing `x:keep` | 1788 7771cb5a, 4 redundant, `x:keep` resolves to `urn:fx334:producer`, `styles.xml` as B3 |
| B6 | simple `BIBLIOGRAPHY`, normalized and rebuilt | 1933 2e58476e, 8 redundant, `styles.xml` as B3. `ns0`: refuses |
| B7 | B4 updated twice | 1497 dcb2080a, 3 redundant, second update byte-equal, `styles.xml` as B3 |
| B8, B9 | B3 with a styles root that binds Word only as `ns0`, with content and empty | `styles.xml` 467 5491f9ac and 358 cf6bf9b9, the inserted style's `xmlns:w` needed |
| H1 | two citations in `header1.xml` | header 973 b459f0b5, 2 redundant. `ns0`: refuses |
| X1, X2, X3 | B4 (X1), B3 with its own `ns0:pPr` (X2) and B4 in an `ns0` header (X3), each after a paragraph `<w:p xmlns:w=...>` | all three refuse, unbound `w` |
| X4, X4b, X5 | T4 after that paragraph (X4), T4 whose begin paragraph binds `w` itself (X4b), G1 after that paragraph (X5) | X4 and X4b refuse, page target not resolved. X5 2914 5475d8a8, 2 redundant |
| BOM-B1, BOM-B4, BOMH-H1 | B1, B4 and H1 in a part that starts with a byte order mark, `w` and `ns0` | `w`: 1164 d74c6d18 with 2 redundant, 1697 0a59211a with 5, header 1126 d436a88e with 2. `ns0`: all three refuse, unbound `w`. Revision 2 refused all six |
| BOM-T4 | T4 in a BOM main part, a control | refuses, `table of contents instruction XML has no start tag` (F-X343) |
| FW-B1, FW-B4 | B1 and B4 under the foreign-`w` root | save, 1230 8670f829 with 8 foreign names and 1723 ed0dd7eb with 14 |
| FW-T2, FW-T3, FW-T4, FW-G2 | T2, T3, T4 and G2 under the foreign-`w` root | 3112 daa686cd with 3 redundant and 3419 0c5e97d9 with 8. FW-T4 refuses, page target not resolved. FW-G2 refuses, `cannot serialize a modified document with a shadowed w namespace`, as HLD 04 states |

Every other part of every package is clean on both trees, apart from one writer outside this story's field results: `customXml/item1.xml` holds 20 redundant `b:` declarations in each of the 27 legs that add bibliography sources (F-X340). With F-X320's pass 2 diff in the Base, the 10 `ns0:r xmlns:ns0` that revision 2 recorded in G1, G2 and X5 `ns0` are gone on both trees (F-X320 S2), which moves those three legs' values (A6, A7, A13). The canonical run without F-X320 (`DESIGN/logs/canonical-probe.log`, revision 1's earlier probe) differs from the Base only in G1, G2 and G3, where F-X320 already removes the caption paragraph declarations its own story editor writes (`DESIGN/logs/legdiff-canonical-base.log`).

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, the dynamic TOC rebuild paragraph, the sentence "Generated entry paragraphs replace only the recorded range." (line 2341).
- `docs/hld/04-opc-and-packaging.md`, the generated-table source projection paragraph, lines 2379 to 2388, "Simple cache expansion closes each replayed subtree over the owner's namespace scope and validates the staged part before publication."
- `docs/hld/04-opc-and-packaging.md`, the generic story content mutation paragraph, lines 420 to 433, which F-X320 extends with the writer-root rule this story reuses.
- `docs/hld/10-bindings-spec.md`, the bibliography paragraph (lines 1498 to 1503), the generated tables paragraph (lines 1525 to 1531) and the `rebuild_toc` paragraph (lines 2034 to 2048).
- `.claude/plans/F-X320-design.md`, Approach 5 and Q-F320-8, the writer-rank root declaration.
- `CLAUDE.md`, Domain conventions, "Prefix-tolerant on read, fixed prefix on write."
- `docs/hld/14-development-backlog.md`, F-X334, line 9590.

## Approach

Three files change: `crates/rdocx/src/field.rs`, `crates/rdocx/src/bibliography.rs` and, for one signature, `crates/rdocx/src/document.rs`. One rule: **a generated or moved field result element declares only the bindings that the scope in effect at its splice position does not already hold, on every top-level element. In the main part, the scope counts `w` as held, and the root declares it, by F-X320's writer-root rule.** A retained element keeps the declarations it carries (Q-F334-2).

### 1. Helpers

Four helpers and one constant in `field.rs`, after `xml_fragment_with_namespaces`:

```rust
/// The bindings of `bindings` that `scope` does not already hold with the
/// same namespace. A field result placed where `scope` is in effect declares
/// only these, so it repeats nothing its ancestors bind.
pub(crate) fn bindings_missing_from(
    bindings: &BTreeMap<String, String>,
    scope: &BTreeMap<String, String>,
) -> BTreeMap<String, String>

/// The namespace scope in effect at each of `offsets` in `xml`: the bindings
/// of every element open there. Content spliced at an offset inherits exactly
/// this scope. One pass. Offsets are physical byte offsets, a leading byte
/// order mark displaced as `story_xml_source_displacement` gives it, and each
/// must fall on an XML event boundary.
pub(crate) fn namespace_scopes_at(
    xml: &[u8],
    offsets: impl IntoIterator<Item = usize>,
) -> Result<BTreeMap<usize, BTreeMap<String, String>>>

/// Declare on each top-level element of `fragment` the bindings of `bindings`
/// that `scope`, the scope where the fragment is placed, does not hold.
fn close_field_result_namespaces(
    fragment: &[u8],
    bindings: &BTreeMap<String, String>,
    scope: &BTreeMap<String, String>,
) -> Result<Vec<u8>>

/// The binding of the `w` prefix that generated field result XML uses.
fn word_binding() -> BTreeMap<String, String>

/// The writer root binding field result publishers rely on in the main part.
/// F-X320's writer-rank rule (Q-F320-8), through `with_writer_root_guarantee`
/// and `declare_writer_root_bindings`, counts it as held where the source root
/// lacks it and declares it on the root at publication.
const WRITER_ROOT_WORD: [(&str, &str); 1] = [("w", W_NS)];
```

`bindings_missing_from` skips `xml`. `namespace_scopes_at` reads with a `quick_xml::Reader`, pushes a scope per start tag (an empty `xmlns=""` or `xmlns:p=""` removes the binding), and returns `Error::Other("field result offset is inside an XML token")` for an offset that is not an event boundary. The reader does not count a leading UTF-8 byte order mark in its position, while every publisher's offset is a byte offset into the physical part, so the helper adds `crate::document::story_xml_source_displacement(xml)` (Base `document.rs:14763`) to `reader.buffer_position()`, as `story_namespace_scope_at` does (pass 2 D1). Without it, every scope read in a BOM part refuses with that error (M19). F-X320's `story_namespace_scope_at` (Base `document.rs:15415`) is not reused because it answers only at an element start and includes that element's own declarations, while bookmark markers land before an end tag and placements need the scope of the open elements. `close_field_result_namespaces` returns the fragment unchanged when nothing is missing and otherwise calls the existing `toc_close_fragment_namespaces` (`:14090`), which declares on every top-level root, so the multi-run fault (Problem 1) goes with the redundancy. F-X334 adds no scope-merge helper of its own. Every main-part scope goes through F-X320's `with_writer_root_guarantee` with `&WRITER_ROOT_WORD`, below, whose `or_insert` keeps an ancestor's binding of `w` to another namespace, so an element under such an ancestor declares `w` locally (FW legs).

A fifth reads scopes for the generated-table and bibliography stories from the physical part, because the wrapper overstates them (Problem 4):

```rust
/// The scope in effect at each `offsets` position of `story.xml`, read from
/// the physical part. The story wrapper declares the scope of the story's
/// first item, own declarations included, so it is not the item's ancestors.
/// In the main part each scope also counts the writer root `w` as held.
fn generated_story_scopes(
    document: &Document,
    story: &GeneratedStorySource,
    offsets: impl IntoIterator<Item = usize>,
) -> Result<BTreeMap<usize, BTreeMap<String, String>>>
```

It maps each offset with the publishers' existing rule, `offset - wrapper_len + range.start`, within the story range, scans the part bytes once and passes each scope through `with_writer_root_guarantee(part, scope, &WRITER_ROOT_WORD)`. The wrapper itself is not changed. Its parse-only users stay on it (`:30586`, `bibliography_end_paragraph_properties`), and every published use now reads physical scopes. Revision 1 called the `bibliography_first_paragraph_properties` wrapper parse-only. It is not: `merge` publishes particles placed in that scope (D1).

**F-X320's writer-root rule, generalized (S1).** F-X320's pass 2 shape has three private functions in `document.rs`: `with_writer_root_guarantee(xml, scope)` (Base `:16470`), the single guarantee merge, `writer_root_guarantee(xml)` (`:16487`) and `declare_writer_root_bindings(xml)` (`:16544`), which since F-X320's D1 adds `story_xml_source_displacement` itself. F-X334 makes the three `pub(crate)` and gives each a binding-list parameter:

```rust
pub(crate) fn with_writer_root_guarantee(
    xml: &[u8],
    scope: BTreeMap<String, String>,
    bindings: &[(&str, &str)],
) -> Result<BTreeMap<String, String>>

pub(crate) fn writer_root_guarantee(
    xml: &[u8],
    bindings: &[(&str, &str)],
) -> Result<BTreeMap<String, String>>

pub(crate) fn declare_writer_root_bindings(
    xml: &mut Vec<u8>,
    bindings: &[(&str, &str)],
) -> Result<()>
```

F-X320's callers pass `&WRITER_ROOT_BINDINGS` and behave as before: `place_content_fragment_namespaces`, `insert_story_fragment`, `set_story_source_xml_in`, both strip sites of `replace_scoped_candidate`, and the test `fx320_writer_root_declarations_follow_the_writer_order`. The field publishers pass `&WRITER_ROOT_WORD`. `writer_root_guarantee` keeps F-X320's main-part test, a root named `document` that binds its own prefix to WordprocessingML, so a related part and a root that already binds `w`, to any namespace, give no guarantee. `declare_writer_root_bindings` declares `w` when the part's bytes after the root start tag contain `w:` as a name token, a raw byte search for `w:` after `<`, `/` or whitespace (text such as `a w:b` also counts, which at worst adds a harmless unused root declaration, and the check stays F-X320's, N2). F-X320's D1 displacement inside it covers F-X334's six call sites, whose raw part bytes can start with a byte order mark: BOM-B1 and BOM-B4 `ns0` save with `w` declared on the BOM root. It declares `w` directly before the root's first declaration of higher writer rank (every other prefix), so `<ns0:document xmlns:ns0=...>` becomes `<ns0:document xmlns:w=... xmlns:ns0=...>`, the order `CT_Document::root_start` replays when the writer later re-roots the part. It runs before every main-part publication of the three operations, so every staged parse sees `w` bound: the simple heading conversion in `rebuild_toc_reporting_rebuilt` (`:3721`), its provisional bookmark XML (`:3859`) and its staged TOC XML (`:3945`), and the final splice of `generated_publish_caches`, `generated_normalize_simple_tables` and `update_bibliography_caches`. In a related part it changes nothing.

### 2. The publishers

Each row is one edit. The scope is the one in effect at the stated position, with the writer root `w` held in the main part.

| Site at af972ce0 | Before | After |
|---|---|---|
| `simple_heading_toc_edit`, runs at `:10297-10311` | four literal `<w:r xmlns:w=...>` | bare runs closed with `word_binding()` against the scope at the `fldSimple` start |
| `insert_toc_bookmarks_xml`, `:12904`, `:12916`, `:12937` | literal markers with `xmlns:w` | bare markers. After collection, one `namespace_scopes_at` over every insertion offset, and each insertion closed against its own scope |
| `end_boundary_bookmark_starts`, `:13277`, `:13299` | literal markers with `xmlns:w` | bare markers, closed once in `rebuild_toc_reporting_rebuilt` (`:3878`) against the scope at each span's `end_paragraph_content_start`. Closing here and not at placement matters: `relocate_end_boundary_bookmark_starts` (`:14172`) byte-matches the staged marker bytes, and a placement-time closure made T5 `ns0` refuse with "end bookmark start was not uniquely staged" (revision 1's first prototype) |
| `dynamic_toc_replacement`, `:13309` | `generated` copied as given | gains `parent_scope: &BTreeMap<String, String>` and closes `generated` with `word_binding()` against it. `rebuild_toc` passes `span.start_paragraph_namespaces`, exact for the main part. `generated_publish_caches` passes the physical scope at `instruction_paragraph_start` |
| `entry_boundary_toc_edits`, `:13483`, `:13486`, `:13515`, `:13532` | literal `<w:p xmlns:w=...>`, runs closed with `w`, moved end content closed with the whole end paragraph scope | `<w:p>` declares `w` only when the begin paragraph's parent scope lacks it. Entry runs closed against the begin paragraph, the end paragraph or the new paragraph's scope. Moved end content closed with `end.namespaces` against the destination's scope, the new paragraph (`:13515`) or the begin paragraph (`:13532`). The begin and end property scans carry the guarantee, so `toc_overlay_tab_particles` (`:14048-14053`) sees it too |
| `toc_overlay_entry_properties`, `:13893`, `:13901` | particles closed with `w` | closed against `scan.namespaces`, the scope inside the retained property root, as `toc_overlay_tab_particles` already does |
| `generated_write_paragraph`, `:29933-29942` | each paragraph closed with `w` | writes the bare paragraph. `generated_publish_caches` (`:29267`) closes the entries against the physical parent scope in both branches |
| `generated_normalize_simple_tables`, `:30636-30659` | literal runs with `xmlns:w` | bare runs closed against the physical scope at `field_start`. The retained cache keeps its closure (`:30654`), because the rebuild in the same call replaces the whole result, so it never reaches a saved part (G2, G3 and G5 save no cache run on either tree) |
| `update_bibliography_caches`, `:31339` | `w:pPr` closed with `w` | closed against the physical scope at `result_start`, the first paragraph's own scope, because a catalogued owner has no separator wrapper |
| `:31392` (D1) | `bibliography_first_paragraph_properties(original, properties, &span.start_paragraph_namespaces)` | the same call with `result_scope`, so the retained `w:pPr` is read, and the generated particles placed, in the first paragraph's physical scope |
| `:31427` | first entry runs, first root only | `close_field_result_namespaces` against that scope, every run |
| `:31450` | each interior entry closed with `w` | closed against the physical scope at `instruction_paragraph_start`, the parent of the first paragraph |
| `:31476-31490` | end boundary paragraph declares every wrapper binding | declares `bindings_missing_from(result_scope, parent_scope)`, exactly the first paragraph's own declarations, so the moved suffix keeps its scope (B5) and `generatedWord` is gone |
| `:31542` | citation runs, first root only | `close_field_result_namespaces` against the physical scope at `result_start` |
| `bibliography.rs`, `merge` and `generated_particle` (`:1034`, `:1255-1261`) | each particle closed with `w` | `generated_particle` becomes a closure over `declared = bindings_missing_from(w, scope)`, the scope at `old.content.start`, or, for an empty `old`, the scope inside its exact retained start tag reopened for insertion. Include that tag's own bindings and all physical ancestors. Never query the empty tag's outside scope for generated children placed inside it |
| `bibliography.rs`, `ensure_bibliography_style`, `:16202` (D2) | literal `<w:style xmlns:w=...>` | a bare `w:style` closed with `xml_fragment_with_namespaces` against the scope at `root.content.end`, or, for an empty root, inside the reopened root tag. A styles root that binds Word only as `ns0` keeps the declaration, now after `w:styleId` (B8, B9) |

One `namespace_scopes_at` pass serves each story in `update_bibliography_caches` (every span's `result_start` and `instruction_paragraph_start`) and each TOC stage. The simple heading edit, each simple generated owner, each generated table owner and the style insertion add one pass of their part, and there are few of them per document. The root guarantee reads only the root start tag.

### 3. Inventory of the 14 `xml_fragment_with_namespaces` call sites

Found mechanically (`grep -n "xml_fragment_with_namespaces" crates/rdocx/src/*.rs`, `DESIGN/logs/inventory.txt`) and then by behaviour, every literal `xmlns:w=` in `field.rs` and `bibliography.rs` outside tests, and every redundant declaration in every saved part of every leg.

| Call site | Function | Publishes | Disposition |
|---|---|---|---|
| `field.rs:9568` | `dynamic_content_control_is_typed` | no, closes a control to parse it in a synthetic document | unchanged |
| `:10291` | `simple_heading_toc_edit` | no, closes the paragraph for `CT_P::from_xml_fragment`. The same function's literal runs publish | unchanged, runs fixed |
| `:14000` | `toc_retarget_style` | no, reads the closed copy and edits `original` | unchanged |
| `:14116`, `:14130` | `toc_close_fragment_namespaces` | through its callers `:13486`, `:13515`, `:13532`, `:13893`, `:13901` and `:14053` | the primitive is unchanged. Each publishing caller passes only missing bindings. `:14053` already did |
| `:29937` | `generated_write_paragraph` | yes | fixed, closure moved to the placement |
| `:30379` | `generated_simple_span` | no, parse only | unchanged |
| `:30526` | `generated_simple_cache_xml` | only transiently, the same call replaces the cache | unchanged, Q-F334-2 |
| `:30586` | `generated_normalize_simple_tables` | no, parses the owner's attributes | unchanged |
| `:31339`, `:31427`, `:31450`, `:31542` | `update_bibliography_caches` | yes | fixed |
| `bibliography.rs:1256` | `generated_particle` | yes | fixed, and its scope corrected by D1 |

Literal writers found by behaviour: the publishing ones are in the table of section 2 (`:10297-10311`, `:12904`, `:12916`, `:12937`, `:13277`, `:13299`, `:13483`, `:30636-30659`, `:31476-31490`, and `bibliography.rs:16202`). Excluded: `:7210` compares bytes and writes nothing. `:7172`, `:11427`, `:16516`, `:16779`, `:30384` and `:31515` build parse wrappers that are never published. `:21962` is the root of the recipients part. The mail merge helpers (`:21969`, `:21977`, `:23284-23294`, `:23471-23499`) and the bibliography source writers (`bibliography.rs:1466`, `:1475`, `:1498`, `:1504`) are F-X340's (Q-F334-5).

### What does not change

- `xml_fragment_with_namespaces` and `toc_close_fragment_namespaces` keep their signatures and behaviour. Parse-only closures are untouched.
- A retained element keeps its own declarations, including ones a predecessor wrote, so re-updating output saved before the fix removes only what the update regenerates (A15). Where the root now declares `w`, a retained producer element that declared `w` itself keeps that declaration (Q-F334-4).
- The story wrapper and every parse-only scope.
- F-X320's story editor routes, including the writer-root bindings they pass (`WRITER_ROOT_BINDINGS`) and its BOM displacement.
- Model-based `insert_toc`, mail merge, templates and bibliography source authoring.

### Semver and outputs

`rdocx` (published 0.17.0) gains no public item and changes no public signature. Saved bytes change for `rebuild_toc` (Native, Python and `rdocx-cli toc rebuild`), `rebuild_generated_tables` and `update_bibliography` (Native only) wherever they wrote a redundant declaration, `styles.xml` included. Each part is byte-equal to the predecessor's with those declarations removed, or differs only in where `xmlns:w` is declared (A14), apart from the leaked `generatedWord` declaration. Sixteen probe legs that refused move to a namespace-correct save (A13, Q-F334-3): fifteen in a part whose root binds the Word namespace only under another prefix, three of them with a byte order mark, and FW-T4 under a root that binds `w` to a foreign namespace. In such a main part the root now declares `w` when it lacks `w`. Two legs that the predecessor saved with citation and bibliography runs in a foreign namespace, FW-B1 and FW-B4, now save them in WordprocessingML (A21). BOM main parts and headers keep saving (A20), where revision 2 had regressed them to a refusal. Four `field.rs` lib tests that pinned the removed declarations, or a main part's per-element `w`, are re-pinned with predecessor and fixed evidence (Test plan). No Word-captured comparison moves (A16). Patch level. Outside the hash harness (Hash harness).

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| A TOC result declares only what its position lacks | `Document::rebuild_toc`, Python `Document.rebuild_toc`, `rdocx-cli toc rebuild` | `close_field_result_namespaces`, `namespace_scopes_at`, F-X320's `with_writer_root_guarantee` | Saved part bytes, every part scanned, reopen, second rebuild |
| A generated table result declares only what its position lacks | `rebuild_generated_tables`, simple owner normalization | `generated_story_scopes` from the physical part | Same |
| Citation and bibliography caches, particles and the Bibliography style declare only what their position lacks | `update_bibliography`, `update_bibliography_with_default_locale` | `generated_story_scopes`, `result_scope` for the first-paragraph merge, `bindings_missing_from` in `merge` and `ensure_bibliography_style` | Same, and repeat byte stability |
| A main part whose root lacks `w` declares it on the root once | The same three operations | `writer_root_guarantee` and `declare_writer_root_bindings` with `WRITER_ROOT_WORD`, shared with F-X320's story editor | Root bytes, staged parses, reopen |
| A part whose root lacks `w` stays namespace-correct | The same three operations | Every top-level element of a fragment, the root guarantee in the main part | Refusal on the predecessor, save and reopen with nothing unresolved |
| Unchanged | `insert_toc`, `update_fields`, `update_all_fields`, `update_layout_backed_fields`, mail merge, templates, story editor routes, WASM | No call into the changed publishers, or F-X320's unchanged binding list | Whole binary outcomes |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `rebuild_toc(&mut self) -> Result<TocRebuildReport>` | New entry paragraphs, entry runs, overlaid particles, moved end content, heading and end boundary bookmark markers declare `w` only where missing. The report is unchanged (entry counts 2, 3, 3, 3, 4 on T1 to T5) | `field.rs:3709`, `:10142`, `:12859`, `:13262`, `:13309`, `:13348`, `:13867` | A1 to A5 |
| `rebuild_generated_tables(&mut self) -> Result<GeneratedTablesReport>` | Entry paragraphs and normalized owner runs declare `w` only where missing. Report unchanged, `(2, [])` | `:28757`, `:29267`, `:29933`, `:30543` | A6, A7 |
| `update_bibliography(&mut self) -> Result<BibliographyUpdateReport>` | Citation runs, first paragraph properties and runs, interior entries, particles and the inserted style declare only missing bindings. The one-paragraph end boundary declares exactly the first paragraph's own declarations. Report unchanged | `:31278`, `bibliography.rs:906-1278`, `:16143` | A8 to A12, A19 |
| A main part whose root binds the Word namespace only as `ns0` | Generated elements are bare and the root gains `xmlns:w` before its first declaration. Saves and reopens with nothing unresolved | Problem 1 and 2, Base `document.rs:16459-16578` | A13 |
| A related part or styles part whose root binds the Word namespace only as `ns0` | Every generated top-level element declares `w` | Approach 2 | A13 X3 and H1, A19 B8 and B9 |
| Namespace correctness | F-X320's scan over every saved part: element and attribute prefixes and `mc` tokens resolve. `Document::from_bytes` alone is not proof | `DESIGN/probes/fx334_probe.rs` `unresolved` | A13, A18 |

## Dependency readiness

The backlog declares F-X320 as the provider. It is integrated at 2523a3af and completed as a genuine local provider at 353320b4, with its final sprint riders retained. The original revision 3 used its pass 2 worker diff. Independent pass 3 now authenticates the actual integrated provider and prototype on the current source-equivalent Base, including document.rs dd964f21 and both named F-X320 tests. No F-X320 implementation or composition is still pending for this edge.

F-X334 depends on F-X320 at these names, which F-X334's implementation must find on the integrated Base:
- `with_writer_root_guarantee(xml, scope)`, the single guarantee merge from F-X320's N2. F-X334 adds the binding-list parameter and calls it from `rebuild_toc_reporting_rebuilt`, `simple_heading_toc_edit`, `insert_toc_bookmarks_xml`, `entry_boundary_toc_edits` and `generated_story_scopes`, instead of a helper of its own.
- `writer_root_guarantee(xml)`, which gains the same parameter.
- `declare_writer_root_bindings(xml)`, with F-X320's D1 byte order mark displacement inside it. F-X334 adds the parameter and calls it before each main-part publication in `rebuild_toc_reporting_rebuilt` (three stages), `generated_publish_caches`, `generated_normalize_simple_tables` and `update_bibliography_caches`.
- `WRITER_ROOT_BINDINGS`, passed by F-X320's own callers, `place_content_fragment_namespaces`, `insert_story_fragment`, `set_story_source_xml_in`, `replace_scoped_candidate` and the binding-list test `fx320_writer_root_declarations_follow_the_writer_order`.
- `story_xml_source_displacement` (canonical), which `namespace_scopes_at` reuses.

F-X320's integrated S2, makes `add_story_bookmark` keep raw `ns0:r` runs bare. Measured on this Base, it moves four values revision 2 pinned, which are re-pinned here and checked again at claim against the integrated F-X320: A6 G1 `ns0` (3464 cfaf839e to 2734 c33e062e, clean), A7 G2 `ns0` (3402 2e36d2f8 to 2672 d53751bb, clean), the A13 control X5 (3502 04a4e678 to 2772 7b383adf, clean) and the A14 tallies. It also closes revision 2's outside finding (a). The F-X320 integration barrier is satisfied. F-X334 still requires a clean claim and current content re-pin. At claim it re-pins `field.rs`, `bibliography.rs` and `document.rs` by content, rechecks the four functions above by name, and reruns RED, GREEN and the mutants on the integrated Base.

F-X329 is integrated (615790ca, completed at 9eeeec64). It changed `field.rs` (85c4d0b7 to 1a57d36f), `document.rs` (1cea5d93 to 5b8af2cb), `template.rs` and `integration_test.rs`. F-X334's `field.rs` edits sit after F-X329's hunks and move by +72 lines, its `document.rs` functions by +16 against revision 2's, and the revision 2 changes merged onto 9eeeec64 with no conflict (pass 2 N1). F-X340 depends on F-X334 and reuses `bindings_missing_from` and `namespace_scopes_at`. F-X343, registered after F-X334, takes the BOM refusals of the TOC and generated-table rebuilds. F-X342, after F-X320, takes the model writer's retained-run redeclarations.

## Acceptance criteria

Fixtures are the probe's, written by the new test with public API only, raw part XML through `OpcPackage` as existing regression tests do. Sources `SRC01` (Lovelace, Engines, 1843) and `SRC02` (Babbage, Passages, 1864), APA sixth edition unless named. The BOM legs prefix the B1, B4 and H1 parts with a UTF-8 byte order mark and an XML declaration, and the FW legs add `xmlns:w="urn:fx334:foreign"` to an `ns0` main part root. Each leg reduces to one string, the outcome, then every saved XML part's name, byte length, sha256 prefix, redundant declarations, unresolved names and foreign names, and `x:keep`'s resolved namespace. One `assert_eq!` compares the vector. Values are from `DESIGN/logs/r3-proto-probe.log`. Apart from the 13 legs revision 3 adds, they equal revision 2's on every leg except G1 `ns0`, G2 `ns0` and X5, which F-X320's S2 moved on both trees (`r3-proto-probe.log` against `r2-proto-probe.log`).

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | T2, `w` and `ns0` | `ok 3`. 1678 ca7fc7cd and 1877 ff8b07f4, no redundant declaration, nothing unresolved | TOC entry boundary | `field_results_declare_only_namespaces_their_position_lacks` in `crates/rdocx/tests/regression_test.rs`, after `generated_table_authoring_smoke_test` | none |
| A2 | T3, `w` and `ns0` | `ok 3`, 1680 b0c75d8e and 1827 c220013c, both clean. Revision 1's `ns0` residual is gone | Simple heading TOC | Same test | none |
| A3 | T4, `w` | `ok 3`, 1700 cdf88d1b, clean | Generic TOC, heading markers | Same test | none |
| A4 | T5, `w` | `ok 4`, 2135 f20552ff, clean | End boundary bookmark starts | Same test | none |
| A5 | T1 | 1877 f495a975 on both trees | Model `insert_toc` unaffected | Same test | none |
| A6 | G1, `w` and `ns0` | `(2, [])`, 2549 ea653521, clean. `ns0`: 2734 c33e062e, clean (revision 2's 3464 cfaf839e held F-X320's 10 `ns0:r xmlns:ns0`, gone with its S2) | Generated table entries | Same test | none |
| A7 | G2, G3, G5, and G2 `ns0` | 2519 3c10c195 for G2 and G3, 2544 a755a6f5 for G5, clean. G2 `ns0`: 2672 d53751bb, clean (revision 2's 3402 2e36d2f8 held F-X320's 10 `ns0:r`). Revision 1's four `w:r` are gone | Simple owner normalization | Same test | none |
| A8 | B1 and B2, `w` | 964 351255f7 and 478 2c39f8f1, clean, reports `(2, 0, [])` and `(1, 0, [])` | Citations | Same test | none |
| A9 | B3 and B5 | 1311 7539d2cc and 1421 fdb17aae, clean, no `generatedWord`, B5's `x:keep` still `urn:fx334:producer` | One-paragraph bibliography | Same test | none |
| A10 | B4 and B7 | 1284 5c930c28, clean. B7's second update is byte-equal to its first | Two-paragraph bibliography, repeat | Same test | none |
| A11 | B6, `w` | 1282 6ace21f5, clean | Simple bibliography | Same test | none |
| A12 | H1, `w` | header 831 0d773a3a, clean, `document.xml` 650 f5dae56d unchanged | Related part | Same test | none |
| A13 | The sixteen legs the predecessor refused: `ns0` B1, B3, B4, B6, H1, T4, T5, X1 to X4b, the three BOM `ns0` legs and FW-T4 | Each saves, nothing unresolved and nothing foreign in any part: BOM-B1-ns0 1189 f044215c, BOM-B4-ns0 1469 9442346a, BOMH-H1-ns0 header 1358 aca9c5e0, FW-T4 2479 d712f827, and 1131 9ad5a83d, 1442 261ba95d, 1411 d3a10363, 1373 d9096d9b, header 1189 34625e7b, 1883 76aaf7ea, 2334 8b854213, X1 1520 4b772b1c, X2 1600 1e4a51b6, X3 header 1902 3309ac2e, X4 1992 e8e4bda5, X4b 1954 565d53c4. Every main part's root declares `w`, every generated element in it is bare, and the header parts declare `w` per element. The one redundant declaration in each of X1, X2, X4 and X4b is the retained producer paragraph's own `xmlns:w` (Q-F334-4). The BOM main parts declare `w` on the BOM root. Controls: B2 `ns0` 597 1fc23669, X5 2772 7b383adf, clean | Root without `w` | Same test | none |
| A14 | Every saved XML part of every leg, 586 parts | After removing redundant declarations from both trees, 546 parts are byte-equal. 7 differ only in where WordprocessingML's `xmlns:w` is declared: B2, T2 and T3 `ns0`, whose roots now declare it, B8 and B9 `styles.xml`, whose style declares it after `w:styleId`, and FW-B1 and FW-B4, where the predecessor declared it nowhere and so wrote those runs in the foreign namespace (A21). 5 differ only by the predecessor's `xmlns:generatedWord` (B3, B5, B6, B8, B9). The other 28 are the parts of the sixteen A13 legs, which the predecessor refused to change | Only declarations change | `DESIGN/probes/strip_compare.py`, `DESIGN/logs/r3-strip-compare.log` | none |
| A15 | Every Base output updated again on the prototype | All 50 run. 48 succeed and reopen with nothing unresolved or foreign in any part, and the BOM-T4 and FW-G2 controls refuse as on the Base. Regenerated elements are clean, retained ones keep their declarations | Output saved before the fix | `DESIGN/logs/r3-reupdate-probe.log` | none |
| A16 | The 79 tests that compare a field, TOC, generated table or bibliography result with a Word capture (`DESIGN/logs/word-captured-tests.txt`) | Same outcome on both trees, none re-pinned | Word-captured comparisons | The whole `regression_test` binary | Final gate |
| A17 | Existing controls | Whole `integration_test`, `regression_test` and rdocx lib outcomes equal to the Base, apart from the four declared `field.rs` re-pins | Every other consumer | Test plan | Final gate |
| A18 | Every saved part of A1 to A15 and A19 to A21 | Nothing unresolved, and no `w`, `r`, `b`, `mc` or `wp` name resolving outside its OOXML namespace | Namespace correctness | Same test | none |
| A19 | B3 to B7 `styles.xml`, and B8 and B9 | 6655 8e6c5bb5, the inserted `w:style` bare under the `w` root. B8 467 59be97d8 and B9 358 f8a387a9, the style declaring `w` under an `ns0` root, nothing unresolved | Bibliography style insertion | Same test | none |
| A20 | BOM-B1, BOM-B4 and BOMH-H1, `w` | Each saves as on the predecessor, now clean: 1022 8d059dd8, 1342 d8c88e2a, header 984 d7f6ea9f. Revision 2 refused them with `field result offset is inside an XML token`. Control: BOM-T4 refuses on both trees (F-X343) | Byte order mark parts | Same test | none |
| A21 | FW-B1, FW-B4, FW-T2 and FW-T3 under the foreign-`w` root, and FW-G2 | FW-B1 1372 c8e6e28e and FW-B4 1865 ad897669 save with no foreign name, where the predecessor wrote 8 and 14. FW-T2 2899 b5e9cf38, clean. FW-T3 2920 935e84b9, one redundant `w:r xmlns:w` (Q-F334-4). FW-G2 refuses on both trees, `cannot serialize a modified document with a shadowed w namespace`, as HLD 04 states | Foreign `w` root | Same test | none |

Semantic predecessor RED: A1 to A4 and A6 to A12 (redundant declarations, and B3 and B6 the `generatedWord` leak), A13 (refusals), A19 (B3 to B7 `styles.xml`), A20 (redundant declarations) and A21 (foreign names and redundant declarations). A5, A16, A17 and the BOM-T4 and FW-G2 controls are equal on both trees. The new test uses only public API present at eb11c8e2, so it compiles on the Base.

### Word-captured comparisons, and how they move

`DESIGN/logs/word-captured-tests.txt` lists the 79 tests at 4c046584, unchanged at af972ce0 and present under the same names on this Base, that call `rebuild_toc`, `rebuild_generated_tables`, `update_bibliography`, `update_fields`, `update_all_fields`, `update_layout_backed_fields` or `update_page_fields` and cite a Word capture, all in `regression_test.rs`: 64 `bibliography_*_match_actual_word` tests and `bibliography_ieee_native_font_and_width_controls_use_shared_metrics`, `dynamic_toc_rebuild_matches_the_pinned_word_update` (`WORD_FIELD_ORACLE`), `rebuilt_toc_uses_localized_styles_section_tabs_and_structural_suffixes`, the two F248 numbering tests, `generated_tables_match_pinned_word_after_source_mutation` and `index_hierarchy_ranges_and_cross_references_match_word`, and the caption, sequence, REF and continuous page cache tests. Each compares parsed facts with the capture, never saved bytes: the bibliography tests parse the Word-captured `<w:p xmlns:w=...>` run XML through `CT_Document::from_xml` and compare `(text, properties)` per run with `Field::cached_display_segments` (for example `bibliography_numeric_switches_match_actual_word`, `regression_test.rs:305560-305610`), the TOC and generated table tests compare entry signatures and records, and the field tests compare cached values. A declaration changes none of those facts, so every comparison holds on both trees and none is re-pinned. What the bibliography tests also assert about bytes is self-consistency, a second `update_bibliography` and an update after reopen saving the same bytes (`:305616-305621`, `:305655-305660`), which holds on the prototype because the regenerated first paragraph properties equal the bytes the first update wrote (B7). The `update_*` tests reach none of the changed functions. Observed in the whole `regression_test` runs of this revision: 78 of the 79 pass on both trees and `capture_f248_word_16_112_numbering_records` is ignored on both, because it needs Word 16.112.3 GUI automation (`DESIGN/logs/r3-base-regression-full.outcomes`, `r3-proto-regression-full.outcomes`).

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Every publisher, `w` root | No redundant declaration | The rule ignored, every binding declared (M1: 44 of 50 legs. Not H1 `ns0`, BOMH-H1 `ns0`, FW-B1 and FW-T4, where every element needs `w` anyway, nor the BOM-T4 and FW-G2 refusals) |
| C2 | Bibliography paragraph that declares a binding its moved suffix uses | Suffix keeps its scope | Scopes read from `story.xml`, whose root folds in the first item's declarations (M2: B5, H1 `ns0`, BOMH-H1 `ns0` and X3, B5 refusing with an unbound `x`) |
| C3 | Multi-run fragments in an `ns0` related part, and in a main part whose root binds `w` to a foreign namespace | Every top-level element declares `w` | Only the first root (M3: the related `ns0` parts H1 `ns0`, BOMH-H1 `ns0` and X3, each refusing with an unbound `w`, and the six foreign-`w` main-part legs. FW-B1 and FW-B4 save the predecessor's bytes, 1230 8670f829 with 8 foreign names and 1723 ed0dd7eb with 14, FW-T2 and FW-T4 refuse with `field result has no start tag`, FW-T3 saves with no entries (`ok 0`), and FW-G2 saves its part unchanged with no entries where the prototype refuses. Revision 2 said the first-root fault cannot show in a main part, which holds only for a main part whose root lacks `w` or binds it to WordprocessingML) |
| C4 | One-paragraph bibliography end boundary | Declares the first paragraph's own bindings only | The inherited wrapper scope, `generatedWord` included (M4: B3, B5, B6, B8, B9 and X2, `w` and `ns0`) |
| C5 | Bibliography property particles under a `w` scope | No `xmlns:w` on `w:pStyle`, `w:ind`, `w:rPr` | Particles always declare `w` (M5: B4 and BOM-B4, `w` and `ns0`, X1 and X2) |
| C6 | TOC entry property overlay | No `xmlns:w` on `w:tabs` | Overlay always declares `w` (M6: T2 `w` and `ns0`) |
| C7 | Generated table entries | No `xmlns:w` on `w:p` | Entries always declare `w` (M7: G1, G2, G3, G5 and X5) |
| C8 | Heading bookmark markers | No `xmlns:w` on markers | Markers always declare `w` (M8: T2 to T5, `w` and `ns0`, X4 and X4b) |
| C9 | End boundary bookmark starts | No `xmlns:w` on the end paragraph's start marker | Starts always declare `w` (M9: T5 `w` and `ns0`) |
| C10 | New TOC entry paragraphs | Bare `<w:p>` | Always `<w:p xmlns:w=...>` (M10: T2 and T3, `w` and `ns0`) |
| C11 | Simple heading TOC conversion | Bare runs | Runs always declare `w` (M11: T3 `w` and `ns0`) |
| C12 | Simple generated owner normalization | Bare runs | Runs always declare `w` (M12: B6, G2, G3 and G5) |
| C13 | Citation caches | Bare runs | Runs always declare `w` (M13: B1, B2 and BOM-B1, `w` and `ns0`, and H1 and BOMH-H1 `w`) |
| C14 | Retained end content moved into a new entry paragraph | Declares nothing the new paragraph holds | The whole former scope (M14: T3 `w` and `ns0`, and FW-T3) |
| C15 | First-paragraph properties in a story whose first item binds `w` itself, `ns0` main part | Particles placed in the paragraph's physical scope | The wrapper scope (M15: B4 `ns0`, BOM-B4 `ns0` and X3, each refusing with an unbound `w`) |
| C16 | Bibliography style inserted under a `w` styles root | Bare `w:style` | The style always declares `w` (M16: B3 to B7, BOM-B4 `w` and `ns0`, FW-B4 and X1 to X3, the fourteen legs that insert the style under a root binding `w`. B8 and B9 need the declaration and stay equal) |
| C17 | `ns0` main part | Root declares `w`, generated elements bare | The writer root not counted as held, so elements declare `w` and the root does too (M17: the sixteen `ns0` main-part legs that publish into a source root, B1, B2, B3, B4, B6, G2, T2 to T5, X1, X2, X4, X4b, BOM-B1 `ns0` and BOM-B4 `ns0`, each saving with per-element `w` declarations under a root that also declares it, for example X1 with 8 and BOM-B4 `ns0` with 7) |
| C18 | `ns0` main part | `w` bound before every staged parse | The guarantee counted but never declared on the root (M18: the same sixteen legs, each refusing or losing its entries (T3 `ns0` `ok 0`), because the bare elements are unbound, for example BOM-B1 `ns0` with `unbound namespace prefix w`) |
| C19 | Model `insert_toc`, `ns0` MERGEFORMAT citation | Equal on both trees apart from the root `xmlns:w` (T1, B2 `ns0`) | Any rewrite of a result that needed no change |
| C20 | Output saved by the predecessor, updated again | Regenerated elements clean, retained ones unchanged | A strip of retained bytes, which Q-F334-2 rejects |
| C21 | A main or related part that starts with a byte order mark, `w` and `ns0` roots | Offsets read as physical byte offsets, every publication succeeds | Reader positions used without the byte order mark displacement (M19: exactly the six BOM legs, BOM-B1, BOM-B4 and BOMH-H1, `w` and `ns0`, each refusing with `field result offset is inside an XML token` as revision 2 did. BOM-T4 refuses on both trees before F-X334's code, F-X343) |

Omitted axes. Footnote, endnote and comment stories reach the same bibliography and generated table code through `generated_story_inventory`, and H1 and X3 cover a related part. The story whose first item declares a binding, the axis Problem 4 names, is covered by B5 (its own paragraph) and X1 to X5 (an earlier paragraph). A default-namespace main part is refused before any splice on both trees, as F-X320 records. Python and the CLI reach only `rebuild_toc`, whose Native legs A1 to A5 cover them.

## Rejected alternatives

- Strip every declaration a placed element repeats, retained bytes included, as F-X320 does for story items. The TOC and bibliography code promises retained bytes ("Close each retained root, without rewriting tokens", "remain byte-for-byte in place"), and the backlog asks only that publishers declare less (Q-F334-2).
- Change `xml_fragment_with_namespaces` to skip bindings the caller's scope holds. Five of its callers close for parsing, where every binding must stay.
- Read scopes from `story.xml`. The wrapper folds the first item's own declarations into the root scope, mutants M2 and M15.
- Fix the wrapper in `generated_table_story_sources`. Its parse-only users rely on the overstated scope, and it is F-X320's `document.rs` function.
- Per-element `w` in a main part whose root lacks it (revision 1). It left a declaration placed before a later re-root, or before a move into a paragraph that already binds `w`, redundant, and F-X320 already has the root rule (S1, M17).
- A separate field.rs root writer for `w`. It would duplicate F-X320's writer-rank placement, where two routes must agree on the root bytes.
- F-X334's own `with_writer_root` merge helper beside F-X320's `with_writer_root_guarantee` (revision 2). Two helpers answered the same question, which bindings a main part root is about to hold, and could drift. Revision 3 passes a binding list to F-X320's single helper instead (S1).
- Treat the foreign-`w` main part like one whose root lacks `w`. The root cannot declare WordprocessingML `w` there, because the prefix is taken, so every top-level element declares it, as in a related `ns0` part (A21).
- Close end boundary bookmark starts at placement. `relocate_end_boundary_bookmark_starts` byte-matches the staged bytes.
- Close the normalized simple cache against the real scope. No saved part ever holds it.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `field_results_declare_only_namespaces_their_position_lacks` in `crates/rdocx/tests/regression_test.rs`, after `generated_table_authoring_smoke_test`, porting the probe's 50 legs with its every-part redundancy, namespace and foreign-name scans as private test helpers | A1 to A13, A18 to A21 |
| local scoped | regression | Predecessor: claim Base with the new test only, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test regression_test field_results_declare_only -- --nocapture` | RED as stated under Acceptance criteria, observed by the probe on this Base (`DESIGN/logs/r3-base-probe.log`) |
| local scoped | regression | Fixed source, same command | GREEN, observed by the probe on the prototype (`DESIGN/logs/r3-proto-probe.log`, `r3-legdiff-base-proto.log`: 47 of 50 legs move, T1, BOM-T4 and FW-G2 equal) |
| local scoped | regression | Strip comparison and re-update, `DESIGN/probes/strip_compare.py` over the two dump sets and the probe's re-update mode over the Base's saved packages | A14, A15 |
| local scoped | regression | Mutants M1 to M19 as `DESIGN/proto/mutants334/apply_mutant.py` (revision 3, with `ALL:` and `RE:` anchors) applies them, run by `run_mutants_r3.sh` in two exports on a fresh copy of the prototype sources each time, sha256 per mutant (`DESIGN/logs/r3-mutants/mutant-shas.txt`) and a verified restore (`chain.log`, two "restored" lines, which name each runner's first mutant) | Each RED exactly on the legs C1 to C21 name, observed against `DESIGN/logs/r3-proto-probe.log` with `legdiff.py` (`DESIGN/logs/r3-mutants/M*.legdiff`). Every mutant leaves a distinct leg set, and M17 and M18 fail the same sixteen legs in opposite ways, redundant against unbound. M19, the dropped byte order mark displacement, fails exactly the six BOM legs. M3 now fails main-part legs too, the six foreign-`w` legs. Both exports restored to 31e77a05, b6ff6755 and dfd3f0b0 (`chain.log`). G1 and X5 `ns0` do not move under M17 or M18, because the caption bookmarks re-root the part through F-X320's writer first |
| local scoped | regression | Whole `integration_test` and `regression_test` binaries and the rdocx lib, Base and prototype | Observed on this revision, both trees run side by side. Base product sources `field.rs` 1a57d36f, `bibliography.rs` 50fcb0f4 and `document.rs` e2de7aa4, prototype 31e77a05, b6ff6755 and dfd3f0b0, every other file equal, F-X320's pass 2 tests included (`DESIGN/logs/r3-base-whole-sources.txt`, `r3-proto-whole-sources.txt`). rdocx lib: 1217 passed and 13 ignored on both trees, per-test outcomes equal (`r3-base-lib-full.outcomes`, `r3-proto-lib-full.outcomes`, about 5500 s each). The four re-pinned `issue289_` tests pass on the Base with the old expectations and on the prototype with the new ones, and `fx320_story_editor_writes_only_needed_namespace_declarations` and `fx320_writer_root_declarations_follow_the_writer_order` pass on both. Whole `integration_test`: equal, 591 passed, 8 ignored and the same two failures on both trees, which come from the export having no git checkout and a missing local file (`legacy_forms_and_building_blocks::cross_consumer_render_fallback_before_empty_assignment`, `public_authoring_conformance_harness::sanitized_public_authoring_fixture_passes_every_conformance_stage`). Whole `regression_test`: 2533 passed and 7 ignored on both trees, per-test outcomes equal (`r3-*-regression-full.outcomes`) |
| local scoped | regression | Re-pins | Four `field.rs` lib tests from the issue289 TOC tab work, changed as `DESIGN/proto/apply_repins.py` (383875e8) applies them, carried unchanged into `field.f334r3.rs` (31e77a05). Three are revision 1's, with the matcher kept (N4): `issue289_retained_tab_overlay_is_byte_stable_without_redundant_stop_scope` (the shell's `(<w:tabs xmlns:w=...>, all "<w:tabs")` counts `(1, 2)` become `(0, 2)`), `issue289_inserted_tabs_root_is_stable_on_repeat_and_reopen` (`1` declared becomes `(0, 1)`) and `issue289_spacing_shell_first_rebuild_is_unchanged` (`(2326, 5fb3151f)` and `(1363, 927ac4f1)` become `(1332, 9c9f1a4a)` and `(866, 724d2359)`, exactly 14 and 7 declarations of 71 bytes, with its doc comment saying why). The fourth comes from S1: `issue289_retained_tab_overlay_declares_w_from_the_retained_tabs_scope` fixture (c), a main part whose root never binds `w`, now expects bare stops (`declares` `true` becomes `false`) because the root declares `w`. Its fixtures (a), (b) and (d), whose roots bind `w`, keep their expectations, and its unresolved-tab check still passes. Revision 3, on this Base: the Base's `field.rs` with the re-pins applied by the same script (`r3-repin-base-sources.txt`) fails exactly these four and passes the other eight `issue289_` tests (`DESIGN/logs/r3-repin-issue289-base.log`). The prototype passes all twelve in its whole lib run (`r3-proto-lib-full.outcomes`), and the Base passes all twelve with the old expectations (`r3-base-lib-full.outcomes`). Revision 2's runs are `r2-repin-issue289-base.log` and `r2-repin-issue289-proto.log`. Before the fourth re-pin, the prototype printed `A16 verdicts [("a", true), ("b", true), ("c", false), ("d", true)]` and a root `<q:document xmlns:w=... xmlns:q=...>` with bare `w:tab` stops (`r2-issue289-a16-before-repin.log`). `DESIGN/probes/fx334_p289.rs` reproduces the old and new shell bytes from the saved package, unchanged on this Base (`r3-p289-probe.log`). The integration and regression binaries need no re-pin. Python and the CLI have none known (Q-F334-7), and the final gate runs both |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass. Observed on this revision in a restored mutant export with the probe examples removed (`DESIGN/logs/r3-proto-fmt-clippy.log`): clippy passes. `cargo fmt --all --check` reported one diff, the line breaks of one `with_writer_root_guarantee` call in `insert_story_fragment`, which `document.f334r3.rs` now carries formatted (`r3-document-fmt.diff`). On the composed F-X320 pass 2 Base nothing else needs formatting, so revision 2's four F-X320 formatting diffs are gone |
| final sprint | risk rider | `/verify --full` with the hash harness, the Python suite and the CLI tests | Pass, harness unchanged |

Test gate: regression. No external oracle is promised. The Word-captured comparisons are existing regression tests (A16).

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the dynamic TOC rebuild paragraph: after "Generated entry paragraphs replace only the recorded range." add "Each generated element and each inserted bookmark marker declares only the namespace bindings its position does not already hold. Moved retained content keeps its own declarations and gains only the bindings its new position lacks. In a main part whose root binds WordprocessingML under another prefix, the root declares `w` at the writer's position and generated elements rely on it."
- `docs/hld/04-opc-and-packaging.md`, the generated-table source projection paragraph: after "validates the staged part before publication." add "Generated entries, normalized field runs, citation and bibliography caches, their property particles and an inserted Bibliography style declare only the bindings their position lacks, read from the physical part rather than the story projection. A retained element keeps the declarations it carries, so output saved before this rule, a producer element that declared `w` itself, and a simple-heading end run generated in an earlier conversion stage can still repeat a binding its parent holds."
- `docs/hld/10-bindings-spec.md`, the generated tables paragraph: after "`rebuild_generated_tables` atomically rebuilds supported caches." add "`rebuild_toc`, `rebuild_generated_tables` and `update_bibliography` declare on each element they generate, in the story parts and in `styles.xml`, only the namespace bindings its position lacks, and declare `w` once on a main part root that lacks it. Retained source elements keep their own declarations."
- `docs/hld/14-development-backlog.md`: the F-X334 size, M, applied by the INT at approval (Q-F334-6).

## Risk routing

- **Serializer output change in a published crate**: saved bytes of `rebuild_toc`, `rebuild_generated_tables` and `update_bibliography`, `styles.xml` included. Exact bytes per leg, the every-part namespace scan, the strip comparison (A14), the re-update of predecessor output (A15), the whole `regression_test` binary with its 79 Word-captured comparisons (A16) and the whole `integration_test` binary and rdocx lib (A17). Final `/verify --full`.
- **XML placement and namespace correctness**: the scope rule, every top-level element, physical-part scopes, the main-part root rule, the `ns0` and X legs (A13, A18), the byte order mark and foreign-`w` legs (A20, A21) and mutants M2, M3, M15, M17, M18 and M19.
- **Shared semantic behavior with multiple consumers**: one rule behind fifteen publishing sites in three operations, each with its own leg and mutant, and F-X320's root helper shared with the story editor, whose callers keep their binding list and their whole-binary outcomes.
- Not triggered: no unit, layout rule, crate edge, trait, generic, module, file, flag or public signature.

## Hash harness

Expected unchanged. `scripts/hash_harness.py` runs only `crates/rdocx/examples/generate_all_samples.rs`. Its only field-related call is `insert_toc`, three times, a model-based Native operation in `document.rs` that reaches no changed `field.rs` or `bibliography.rs` function. `grep -nE "update_bibliography|rebuild_toc|rebuild_generated_tables|insert_citation|insert_bibliography|insert_table_of|insert_index|update_fields|set_mail_merge" crates/rdocx/examples/generate_all_samples.rs` finds nothing. The `document.rs` change keeps F-X320's binding list for the story editor's callers, so samples that edit stories write the same root bytes. Observed: `python3 scripts/hash_harness.py --check` on this revision's sources reports "hash_harness: 49 entries match" (`DESIGN/logs/r3-proto-hash-harness.log`, which starts with the source hashes 31e77a05, b6ff6755 and dfd3f0b0). Any delta at implementation blocks.

## Implementation checklist

- [x] Claim after F-X320 integrates. Re-pin `field.rs`, `bibliography.rs` and `document.rs` by content on the integrated F-X320 (F-X329 is already in), and recheck the values F-X320's S2 moved (A6 G1 `ns0`, A7 G2 `ns0`, A13 X5, A14 tallies) against the integrated F-X320
- [x] Predecessor RED with the new test only, own target
- [x] Product: Approach 1 and 2, the `document.rs` generalization included
- [x] GREEN, then the mutants of the Test plan with sha256 and restore, including Q88 M20
- [x] The re-pins of the Test plan, each with predecessor and fixed evidence
- [ ] Whole `integration_test`, `regression_test` and rdocx lib outcomes against the predecessor, F-X320's own tests included
- [x] HLD 04 and HLD 10 sentences
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X334, write field results without a redundant run-level w namespace`, with `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every promised operation has an entry point and an A-ID: `rebuild_toc` (A1 to A5), `rebuild_generated_tables` (A6, A7), `update_bibliography` (A8 to A12, A19), the part without `w` (A13), only declarations change (A14), predecessor output (A15), the Word-captured comparisons (A16), unchanged consumers (A17), namespace correctness (A18), BOM parts (A20) and a foreign `w` root (A21). The publisher inventory covers the 14 call sites by helper name, the literal writers by behaviour and every saved part by scan, each with a disposition, and every publishing site and both new mechanisms have a mutant that fails only on its legs. The scope rule has one owner, `bindings_missing_from` over a scope from `namespace_scopes_at` or `generated_story_scopes`, passed through F-X320's `with_writer_root_guarantee`, and the main-part root rule has one, F-X320's `declare_writer_root_bindings`, so the TOC, generated table, bibliography and story editor publishers cannot disagree on what a position holds or on the root bytes. No public operation is added. No cached projection, numeric rule or performance budget is involved: the added cost is one parse of a part per TOC stage, per bibliography story and per simple or generated owner or style insertion, plus one root tag read. Revision 4 is approved by the INT after the independent contract closure and adoption below. Independent implementation microscope and final acceptance remain separate obligations.

## Findings outside scope

- **Raw `ns0:r` field runs after `add_story_bookmark`.** Revision 2 found 10 redundant `xmlns:ns0` in G1, G2 and X5 `ns0` on both trees. F-X320's S2 closed it in F-X320's pass 2 worker diff, and this revision's Base measures all three clean (Q-F334-5 (a)).
- **Byte order mark refusals outside the field result splice.** BOM-T4 refuses on both trees in `rebuild_toc` before F-X334's code runs, and the reviewer found the same class in `rebuild_generated_tables` and the Bibliography style insertion. Registered as F-X343 at eb11c8e2. Not F-X334's.
- **Model writer redeclarations after a rebuilt TOC.** After `rebuild_toc`, a later model edit such as `add_paragraph` redeclares `xmlns:w` on the TOC entries' `w:tabs` and `xmlns:ns0` on the TOC field's retained runs in an `ns0` part. That is the model writer's retained run path, folded into F-X342 at eb11c8e2. Not F-X334's.
- **Mail merge parts and bibliography source authoring.** `set_mail_merge_package` writes redundant `xmlns:w` through four helpers into `settings.xml` and `recipientData.xml`, and `add_bibliography_source` writes 20 redundant `b:` declarations into `customXml/item1.xml` (visible in every B, H and X leg on both trees). Registered as F-X340, after F-X334 (`docs/hld/14-development-backlog.md:9650`, Q-S961-INT-51).
- **Pre-existing `ns0` TOC refusals.** On the Base the generic TOC refuses in an `ns0` part with "page target _Toc1 was not resolved". The cause is the bare `<w:p>` generated entries (Problem 2), which this story fixes, so the finding closes here.

## Open questions

Under the user's ruling that every open design question takes the drafter's or INT's recommendation, each row records the recommendation as the answer.

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F334-1 | F-X334 Approach 2, A1 to A4, A7, A19 | The backlog names the 14 `xml_fragment_with_namespaces` call sites. A behaviour search finds literal `xmlns:w` writers in the same publications: the converted simple field runs, TOC bookmark markers, new TOC entry paragraphs, the bibliography end boundary and the Bibliography style in `styles.xml`. Fold them in (A) or leave them (B). Recommendation A | Answered A by the INT after pass 1, with `ensure_bibliography_style` (D2) added |
| Q-F334-2 | F-X334 Approach, A15, HLD impact | Declare less on generated or moved elements and keep retained declarations (A), or also strip retained top-level declarations as F-X320 does for story items (B). Recommendation A. The TOC and bibliography code promises retained bytes, and the backlog asks to declare only what the ancestors lack. Re-updating predecessor output keeps its old declarations (A15) | Answered A by the INT after pass 1, with the HLD sentences stating the retained-element exception (S2) |
| Q-F334-3 | F-X334 A13, A21, semver | In a part whose root binds the Word namespace only under another prefix, twelve probe legs move from an atomic refusal to a namespace-correct save, sixteen in revision 3 with the three BOM `ns0` legs and FW-T4. Accept (A) or keep the refusals (B). Recommendation A, a patch-level correction with no public signature change | Answered A by the INT after pass 1. Revision 3's four added legs are the same class, so the answer is recorded as covering them, and FW-B1 and FW-B4 are claimed as a fix in A21 and Semver (S2) |
| Q-F334-4 | F-X334 Approach 1, A2, A7, A13, F-X320 Q-F320-8 | In a main part whose root lacks `w`, declare `w` per generated element (A, revision 1) or adopt F-X320's writer-root rule (B). Recommendation B. It removes revision 1's two residuals and keeps one root policy for the story editor and the field publishers. Measured consequence, not a blocker: a retained producer element that declared `w` itself, such as X1's lead paragraph or X4b's begin paragraph, keeps that declaration though the root now holds it (one each in X1, X2, X4 and X4b), because Q-F334-2 keeps retained bytes. Revision 3 adds FW-T3, whose end run is created by this story's simple-heading conversion under the foreign `w` root. That generated run declares WordprocessingML `w` and keeps the declaration when subsequently moved into a new entry paragraph that declares it | Answered B by the INT after pass 1 (S1). No blocker found |
| Q-F334-5 | Findings outside scope, F-X320, F-X340, F-X342, F-X343 | (a) The `add_story_bookmark` raw-run declarations go to F-X320, whose review is checking that route. (b) Mail merge, four helpers into `settings.xml` and `recipientData.xml`, and (c) bibliography source authoring into `customXml/item1.xml` are registered as F-X340, after F-X334 | Answered by the INT after pass 1 as stated, F-X340 registered at af972ce0. (a) is closed by F-X320's S2, measured clean on this Base. Pass 2 added F-X343 (byte order mark refusals) and widened F-X342 (model writer TOC redeclarations), both outside F-X334 |
| Q-F334-6 | F-X334 size | Keep S (A) or resize to M (B). Recommendation B: fifteen publishing sites in two files, a shared root helper in a third, sixteen refusal-to-save changes and mutants M1 to M19 | Answered B by the INT, applied at approval |
| Q-F334-7 | F-X334 Test plan | Run the Python suite locally (A) or only in the final gate (B). Recommendation B. Python reaches only `rebuild_toc`, from `test_core.py`, `test_python_docx_parity.py` (`:831`, `:953`, `:1022`, `:1091`, `:1130`), `test_rendering_threads.py:399` and `typing_smoke.py:295`. None pins output bytes or declarations, and the only nearby hash is of a fixture input | Answered B by the INT after pass 1, with the search scope restated (N5) |

## Codex adoption of independent contract pass 3

The actual independent continuation is .claude/reviews/F-X334-design-contract-pass-3.md, with zero defects, zero smells and three wording/pin nitpicks. N1 is adopted in Current pins and Dependency readiness, including the actual 1,231-case lib coverage and its separate configurations. N2 names fx320_writer_root_declarations_follow_the_writer_order beside the production callers. N3 attributes FW-T3's retained declaration to this story's simple-heading conversion, not producer-authored input, in Q-F334-4 and the HLD qualification. Historical pins and attempts remain explicitly historical.

The eleven previously unverified mutant render reports now independently match their exact custody differing-leg reports after successful builds and probes. The original partial review's eight other mutants remain attributed observations at the same product identity. The prototype source closure is restored exactly. Formatting, strict all-target/all-feature rdocx clippy and prose pass. The 79 existing Word-captured regressions retain 78 passes and one ignored case, with no re-pin. Python, CLI, actual native application observations and the full integrated union remain final debt under Q-F334-7.

## INT approval and genuine local provider gate

The Codex INT approves revision 4 after adopting those three non-behavioral corrections to the zero-defect, zero-smell contract. Q-F334-6's answered resize to M is applied consistently in the HLD, backlog and sprint tables. No source behavior or public signature is changed by this adoption.

The genuine LOCAL provider gate for F-X340 and F-X343 is the committed field_results_declare_only_namespaces_their_position_lacks regression, with actual claim-Base RED and fixed GREEN, its affected F-X320/root-order and issue289 controls, scoped formatting/clippy, required local mutant/namespace evidence, and a zero-defect, zero-smell, zero-nitpick independent microscope. The probe's design observations are inputs, not a substitute for proving that committed regression. Source and HLD must implement the approved contract before that review.

After actual integration, that explicitly approved local gate may support the bounded provider-prefix completion in existing run state and BACKLOG/CURRENT_SPRINT, with the integrated source an ancestor of each consumer Base. The plan stays approved and all named full, hash, native, binding, schema and oracle riders stay pending. AS_BUILT and SPRINT_TRACKER wait for actual final acceptance. No unperformed oracle gate unblocks a consumer.

## INT implementation clarification, Q-S961-INT-88

The worker's actual current-source challenge exposes an in-contract gap in the empty-old merge branch. A related ns0 header has no inherited w, but its retained self-closing pPr or nested rPr binds w to Word. Generated particles inserted after reopening that exact tag inherit its binding. The old full.start query describes the outside and wrongly adds redundant child declarations. The existing per-position contract already requires the inside scope. The INT adopts that correction, without changing the public contract or allowing declaration stripping.

The six actual public cases compare self-closing own-w, explicitly opened own-w and self-closing no-own-w forms for pPr and nested rPr. The provisional F334 product saves/reopens all6, with3redundant generated declarations for self-closing pPr and4for self-closing nested rPr, while their opened/no-own controls have0. All cases retain unresolved[] and foreign0. Actual claim-Base libraries refuse the first3 at the earlier unbound citation-cache boundary, so no claim is made that every exact challenge previously saved. The original50case pins remain unchanged.

Amendment A22 requires all6cases to obey the same per-position rule, preserve retained tag bytes/unknown content and required declarations, with proper source/namespace and save/reopen assertions in the existing regression. Follow the existing ensure_bibliography_style opened-prefix pattern to read the scope inside a retained empty tag. Correct the stale implementation comment. No new module, API, allocator or generic helper is needed. Add precise M20 reverting only the empty-old scope to prove this branch is discriminated, while all original19mutants remain applicable on final source. Preserve failed test-literal transport attempts separately from the actual corrected47/50claim-Base RED and fixed50GREEN.

This is implementation remediation within the approved general rule. The INT approves this narrow algorithm clarification under the standing ruling. The worker must acknowledge it before edits, record pre-fix asserted RED/fixed GREEN for the additional cases, rerun affected original/issue289/root-order/public/re-update/source/lint checks and obtain independent implementation microscope until0defects0smells0nitpicks. No microscope, completion or final gate is supplied by this clarification.

## Claimed implementation checkpoint

Actual claim Base is 3cbc05e4ee85b40bb8c2365823a09acd5e8e2ae1 on work/f-x334-codex. The worker adopts canonical Q88 clarification at 74c3d424, plan 269e1247, without replacing current F331 or F337 source with historical full prototypes. Base field b8a94c86, bibliography 50fcb0f4, document 075a539d and template f8c1710f are preserved in the 358-input capture. Small guarded hunks implement this contract and the Q88 reopened-empty-container rule. Template source remains exact.

The corrected committed regression has actual claim-Base semantic RED, with 47 of 50 leg blocks differing, and actual final GREEN for all original 50 pins plus all six A22 cases. The first raw-literal port attempts are preserved as invalid discriminator transport and receive no semantic RED/GREEN credit. The A22 pre-repair assertion records three and four redundancies on the two self-closing own-w cases and zero on four controls. Final source records zero on all six, retains exact tag metadata and opaque bytes, keeps required declarations, reopens, and makes self-closing and opened forms equal across saved XML parts.

Actual Base and final issue289 groups each pass 12 cases, with exactly four declared expectation bodies changed and eight unchanged. Base and final F-X320 controls pass three cases. Strict all-target/all-feature lint passes. All 20 actual mutations are detected, with exact historical semantic reports for M1 to M19 and the actual committed A22 assertion failing with exit 101 for M20. All 358 inputs are restored exactly, the shipping producer is rebuilt, and the committed regression passes again. The final public 50-leg vector and fresh strip 546/7/5/28 and reupdate 48 successes and two expected refusals retain the approved original observations on current source.

HLD04 qualifies its main-root sentence with the existing absence-of-w condition, matching A21 and HLD10. A retained foreign w binding is preserved and generated roots close locally. This clarifies existing intent. HLD14 size M is already present at claim and is owned by INT.

No whole-current-suite, hash, Python, CLI, schema, native application or full integrated acceptance is claimed here. Historical whole observations retain their actual source/configuration attribution. The hash harness is expected unchanged for this feature, with actual final qualification pending and all 49 baseline entries untouched. The plan remains approved. Independent implementation microscope and the final riders remain pending, with AS_BUILT and SPRINT_TRACKER owned by INT.

Final source identities are field.rs `29e6911b`, bibliography.rs `d0dda32e`, document.rs `3d7a555d`, regression_test.rs `67e21217` and unchanged template.rs `f8c1710f`. The full 358-input final manifest is `f92779840f8cfe253cbcee72d247f315fa2dbc99b0975b6937f42ebcadf7cee3`. Actual mutation records are `2ddac986ae3ded078b78d2904166b434880060e9a23ac34a81e8342fbd53089e`. Evidence is retained under `/private/tmp/s961-f334-codex-implementation`. DEV and TEST opt-level 1 are semantic configurations only, with pinned Rust 1.97.1, locked/offline Cargo, two jobs and RUST_MIN_STACK 8388608. No timing, RSS or native application acceptance is inferred. Formatting, prose, all 26 adapters and diff checks passed before final factual metadata reconciliation. The affected final prose/diff checks follow this checkpoint. Independent microscope remains pending, so no provider completion, prepare or commit is claimed.

## Actual scoped review and preparation checkpoint

Independent implementation microscope pass1 reports0defects0smells0nitpicks, reportf31225f4. The INT read the entire report and reconciled its actual4973tracked/358compile-input authentication, all A1-A22local coverage and public/Source boundaries. Reviewer independently replays the restored56case committed assertion with child0 and retainedM20 with child101, without source or target writes. No implementation change follows the review.

The approved genuine LOCAL provider checks are satisfied at this frozen worker source. Preparation uses sprint-final-acceptance only to preserve final debt, not to set done. Integration and a separate INT provider checkpoint must establish exact source equality and ancestry before F340/F343 claims. Whole-current A16/A17binaries, final hash49, Python/CLI, schema/native/Word/oracle and full sprint/risk/compatibility riders remain pending. Plan stays approved and delivery ledgers remain untouched. The source commit intentionally changes generated namespace closure and the absent-w main-root binding, preserves retained XML and declares no public API or baseline change.
