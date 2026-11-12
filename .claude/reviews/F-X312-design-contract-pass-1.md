# F-X312, design contract, pass 1

**Reviewed**: draft `/private/tmp/s961-f312-design-1/F-X312-design.md`, sha256 886bfde468fa4d225b588c37d48120e7f9555a584cc8bc6216fbf644a670ac5a, pinned at canonical 972180c0
**Reviewer**: claude independent design reviewer
**Verdict**: 0 defects, 2 smells, 3 nitpicks

Binding decisions: Q-S961-INT-11, Q-S961-INT-13 (exact round trip through character references), Q-S961-INT-14 (the shared `oxml-opc` writer fix, which also reaches rpptx, sml and chart, for these values only) and Q-S961-INT-15 (`w:` attributes are F-X314).

## Defects

None.

## Smells

### S1. Mutant W5 is RED in A1 and A2 too, so the predeclared "exactly" outcome is wrong

`F-X312-design.md:232` defines W5 as the helper removed, which is the predecessor writer, plus `parse_relationship` reading with `decode_and_unescape_value`. `:235` says "W4 and W5 pass A1", and `:219` says every other `oxml-opc` relationship test passes on each mutant.

Without the helper, W5 writes the literal tab. A1's substring check `Target="https://example.com/a&#9;b"` (`:168`) and A2's "the output holds `a&#9;b` and `c&#10;d`" (`:169`) therefore both fail. The recorded mutant run will contradict the declared expectation and force a mid-implementation revision.

The rejected implementation C4 names (`:192`) is "a reader that stops normalizing instead of fixing the writer". Two ways to make W5 match its declared outcome:
- Keep the fixed writer and change only the reader. A1 and A2 then pass, because a character reference decodes to its character under both readers, and only A3's literal-read legs fail.
- Keep the current W5 and declare it RED in A1, A2 and A3.

### S2. The semver statement omits the cross-family publication the fix needs

`:133` and `:251` treat the change as a compatible `oxml-opc` bug fix with no public item changed, and leave the numbers to "the release story". `oxml-opc` (`crates/oxml-opc/Cargo.toml:5`, version 0.15.0, `publish = true`) is published only in the `rpptx-vX.Y.Z` family (`.claude/commands/release.md:18-21`). `rdocx-opc` re-exports it (`crates/rdocx-opc/src/lib.rs:3`), and the `rdocx` family is exactly seven other crates (`.claude/commands/release.md:15-17`).

So an `rdocx` `v*` release alone does not deliver the fix to crates.io users of `rdocx`. Their resolver keeps the registry `oxml-opc` until an `rpptx` family release publishes a new `oxml-opc` 0.15.x. The PyPI `rdocx` wheel builds from source and gets the fix from the `rdocx` family release.

The risk row "Public API of a published crate" (`.claude/skills/risk-routing.md:28`) concerns semver impact of a published crate, and the plan routes it as "Not triggered". A changed output of the public `Relationships::to_xml` is a behaviour change of a published API, even if a compatible one.

Required: route that row, and state that delivery to Rust registry consumers requires an `rpptx` family publication of `oxml-opc`, which `/release` must coordinate.

## Nitpicks

### N1. The inventory misses two rpptx relationship writers outside `to_xml`

`crates/rpptx/src/lib.rs:15444` (chart relationship additions) and `:16432` (layout relationship insertion) build `<Relationship .../>` strings with `quick_xml::escape::escape` only. They splice new records into the source and reread with `Relationships::from_xml`, comparing the result with the expected items (`:16442-16445`).

Both keep existing record bytes verbatim, so an opened `&#9;` survives. A new item holding a tab would reread spaced, fail the comparison and refuse. Their new targets are internal part names, so neither breaks the contract. List them with `rebind_for_import` (`F-X312-design.md:62`) as consistent splice writers.

The `oxml-sml` and `oxml-chart` row (`:64`) mentions only authoring. Opened workbooks those crates regenerate gain the same preservation, which is within Q-S961-INT-14.

### N2. A7 cites the wrong rpptx path for its RED mechanism

A7 (b) calls `set_run_hyperlink` (`:174`), which reaches `set_run_click` (`crates/rpptx/src/lib.rs:13938-13966`, `:14085`). That adds through `add_external` at `:14184` and installs with `set_part_rels` at `:14242`. The plan cites `set_shape_click_action` and `add_external` at `:13846` instead (`:61`, `:157`, `:174`). The mechanism is the same, but cite the path the leg actually takes.

### N3. The HLD 04 sentence overstates its reach

The proposed sentence (`:241`) ends "An external target holding them therefore round-trips exactly in every format". The rule is in the OPC relationship serializer. It governs OPC and Flat OPC packages (A4), while ODT, EPUB, HTML and PDF exports read the model value. Say "in OPC and Flat OPC packages".

## Verified facts

- **Root cause.**
  - At 972180c0, `Relationships::to_xml` (`crates/oxml-opc/src/relationship.rs:552-589`) returns the retained source when the items are unchanged (`:555-558`). Otherwise it writes `Id`, `Type`, `Target` and then `TargetMode` through `push_attribute((&str, &str))` (`:577-581`).
  - In quick-xml 0.41.0 (`Cargo.lock:1452-1453`), that tuple conversion calls `escape` (`src/events/attributes.rs:437-450`), which replaces only `<`, `>`, `&`, `'` and `"` (`src/escape.rs:115-117`), so tab, LF and CR are written literally.
  - `parse_relationship` (`relationship.rs:1094-1122`), the splice parser (`:992-995`) and Flat OPC `push_relationship` (`crates/rdocx/src/flat_opc.rs:1036-1039`) all use `decoded_and_normalized_value`. The plan correctly keeps the readers and fixes the writer.
- **Escaping composition.** `escape_relationship_value` runs `escape` first and then replaces the three characters (`F-X312-design.md:96-101`). `escape` never emits a tab, LF or CR, and the inserted `&#9;`, `&#10;` and `&#13;` are added after escaping, so nothing is escaped twice. The value is then pushed through the raw `(&[u8], &[u8])` conversion, which copies bytes unchanged (`src/events/attributes.rs:416-435`). The same `escape(..).replace(..)` shape already exists at `crates/rpptx-oxml/src/namespace.rs:305-310`.
- **Attributes escaped.** All four, `Id`, `Type`, `Target` and `TargetMode`, keep their order. The root `xmlns` stays a constant.
- **Unchanged bytes.**
  - For a value without the three characters, the helper output equals the old `escape` output, so regenerated bytes are identical.
  - The source early return stays first, so an unchanged opened part keeps its bytes, including `&#x9;`.
  - Package serialization regenerates only owners that differ from what was read (`crates/oxml-opc/src/package.rs:1003-1015`, full path `:1357-1363`).
  - Flat OPC embeds `to_xml` bytes (`flat_opc.rs:455-470`) through `copy_xml_without_declaration` (`:538-553`), which rewrites events without re-escaping, so references survive into the Flat OPC bytes.
- **Signature writer.** Its separate `escape_attribute` already writes hexadecimal references for the three characters (`crates/oxml-opc/src/signature.rs:1460-1471`) and is unchanged.
- **Consumers.**
  - rpptx setters refuse control characters before any change (`crates/rpptx/src/lib.rs:13948-13958`).
  - `rebind_for_import` refuses control characters in `Type` and `Target` (`relationship.rs:306-318`).
  - `oxml-sml` and `oxml-chart` reach relationships only through `OpcPackage` and author no external target.
  - rdocx has no relationship string writer outside `to_xml`.
- **F-X311 evidence deltas.**
  - `/private/tmp/s961-f311-impl-1/logs/digests-fixed-1.json` `A2` has sixteen rows. Exactly six, `direct` and `block_control` for `a\tb`, `a\nb` and `a\rb`, reread `https://example.com/a b` today.
  - `url-inventory-fixed.json` `valid` holds exactly the six rows named: three body rows that return and reread spaced, and three header rows raising "authored hyperlink relationship was lost".
  - The F-X311 `url_valid` leg asserts only twin equality and paragraph text (`crates/rdocx-py/tests/test_core.py:14939-14948`).
  - The Native F-X311 tests compare checked and infallible twins (`crates/rdocx/src/document.rs:86882-86895`).
  - So the declared deltas are complete, and no F-X311 test turns red.
- **Hash.** `scripts/hash_harness.py:42-46` hashes only `word/document.xml`, `styles.xml` and `numbering.xml`, plus the PNG and PDF of samples whose generator authors no external link (`crates/rdocx/examples/generate_all_samples.rs` holds tabs only as paragraph text, `:351-366`). "Unchanged" is correct.
- **Acceptance rows and mutants.**
  - A1 rejects W1, W2 and W3 through exact written-form substrings and item equality.
  - A3's pinned predecessor bytes reject W4.
  - A2's pre-edit source equality and `unchanged_relationship_parts_serialize_byte_for_byte` (`relationship.rs:1609-1625`) reject W6.
  - A5 discriminates the story writers at the "lost" check (`document.rs:35972`).
  - A6 and A11 cover opened regeneration, and A12 pins the unchanged controls, including no `&#32;`.
  - The named helpers and tests exist at the cited lines: `test_core.py:1688`, `:2393`, `:4610`, `:14589`, `:14861-14892`, `:14910`, `:15030`, `document.rs:86671`, `:86718`, `:86861`, `:86916`, `integration_test.rs:36243`, `relationship.rs:1491`, `:1587`, `:1609`, `:1628`, and `crates/rpptx/tests/integration.rs:17886`, `:17920`, `:17934`, `:18081`, `:22781`.
- **HLD.**
  - The HLD 04 anchors exist (`docs/hld/04-opc-and-packaging.md:142-158`, `:603-608`), and the proposed sentence is consistent with the tab, LF and CR admission at `:147-150`.
  - The HLD 10 anchor "publication with `PackageError` naming the relationship part, line and column." is at `docs/hld/10-bindings-spec.md:1827`.
  - The HLD 14 F-X312 entry is at `:9359-9369`, and its dependents F-X314 (`:9387`) and F-X313 (`:9375`) are as stated.
- **Parser and serialiser risk row.** Element and attribute order are unchanged, the default namespace is still written, and the verbatim preservation is the source early return, proven by existing and new tests. The routing is correct.
- **Trackers.** At 972180c0, F-X311 is `in-progress` in `docs/sprints/CURRENT_SPRINT.md:51` and `BACKLOG.md:893`. The uncommitted working tree now shows `done`, which does not affect the pin.

## Not completed

- No build or test was run. The probe logs under `/private/tmp/s961-f312-design-1/logs` were not re-executed.
- The python-docx and expat oracle facts were taken from the plan's logs and not reproduced.
- A7's predecessor outcome, a silent space or a refusal on regeneration, remains for the implementer to record, as the plan says.
