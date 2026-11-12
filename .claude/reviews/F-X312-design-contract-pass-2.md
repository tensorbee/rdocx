# F-X312, design contract, pass 2

**Reviewed**: draft revision 3 `/private/tmp/s961-f312-design-1/F-X312-design.md`, sha256 bd2113d90d75efaf4b528bc71b6d3ee8d4e9893bdb8ce3517b40403f07c4054b. The previous revision, `F-X312-design.rev2.md`, has sha256 886bfde4. Pinned at 49753f76.
**Reviewer**: claude independent design reviewer
**Verdict**: 1 defect, 0 smells, 0 nitpicks

## Pass 1 disposition

| ID | Status | Evidence |
|---|---|---|
| S1 | Open, superseded by D1 below | Revision 3 keeps the fixed writer and changes only the reader, as pass 1 asked (`F-X312-design.md:240`). It also declares W5 RED only in A3's literal-read legs (`:227`, `:243`). The reader API it names still normalizes, so W5 cannot fail anywhere (D1). Pass 1 S1 was written on the same wrong premise about that API, and this review corrects it |
| S2 | Closed | The section "Semver and release family" (`:133-142`) states the behaviour change of the published `Relationships::to_xml`. It records that `oxml-opc` ships only in the `rpptx` family (`.claude/commands/release.md:15-21`), that crates.io users of `rdocx` get the fix only from an `rpptx` family release, and that the PyPI wheel gets it from the `v*` release. It passes the obligation to `/release-notes` and `/release`. The "Public API of a published crate" row is routed (`:259`), and the checklist records the obligation (`:280`) |
| N1 | Closed | `chart_relationships_candidate` (`crates/rpptx/src/lib.rs:15326`, called at `:14997-14999`) and `edit_master_layout_relationship` (`:16320`) are inventoried with their splice and reread behaviour (`F-X312-design.md:63-64`). The sml and chart row notes opened-package preservation (`:66`) |
| N2 | Closed | The A7 RED mechanism now cites `set_run_hyperlink`, then `set_run_click` (`lib.rs:14085`), `add_external` at `:14184` and `set_part_rels` at `:14242` (`F-X312-design.md:61`, `:165`, `:182`) |
| N3 | Closed | The HLD 04 sentence now ends "in OPC and Flat OPC packages" (`:249`) |

## Defects

### D1. W5 is an equivalent mutant, because `decode_and_unescape_value` also normalizes

`F-X312-design.md:240` defines W5 as `parse_relationship` reading with `decode_and_unescape_value(decoder)` instead of `decoded_and_normalized_value`, "so it stops normalizing". `:227` and `:243` declare W5 RED only in A3's literal-read legs.

In quick-xml 0.41.0 (`Cargo.lock:1452-1453`), `Attribute::decode_and_unescape_value` is deprecated, and its body is `self.decoded_and_normalized_value_with(XmlVersion::Implicit1_0, decoder, 1, resolve_predefined_entity)` (`src/events/attributes.rs:340-349`). That is exactly what `decoded_and_normalized_value(XmlVersion::Implicit1_0, decoder)` does (`:205-212`). `unescape_value` normalizes the same way (`:297-302`).

So W5 changes nothing observable:
- A3's literal tab, LF, CR and CRLF still read as a space, and W5 passes every test.
- The declared outcome "W5 RED only in A3" will not occur, and C4's "a reader that stops normalizing" (`:200`) has no discriminating evidence.
- No workspace lint denies `deprecated`, so the mutant compiles with a warning and runs.

Required: define W5 with a reader that really skips attribute value normalization. One option is `quick_xml::escape::unescape(&decoder.decode(&attribute.value)?)`. `unescape` resolves predefined entities and character references and leaves literal whitespace alone (`src/escape.rs:222-224`, `:265-300`). Then restate the expected outcome: RED only in A3's literal-read legs, with A1, A2 and A3's byte pin passing.

## Smells

None.

## Nitpicks

None.

## W5 premise: no literal whitespace in existing relationship values

Confirmed. A scan of every `Id`, `Type`, `Target` and `TargetMode` attribute value written in a string literal under `crates/oxml-opc/src` at 49753f76 finds none holding a literal tab, LF or CR, an escaped `\t`, `\n` or `\r`, or a `&#9;`, `&#10;`, `&#13;` or hexadecimal equivalent. The only matches are code in the signature writer (`crates/oxml-opc/src/signature.rs:1005-1009`), not test XML.

Other occurrences of tab and CR escapes in `crates/oxml-opc/src` are outside relationship attribute values:
- element text in `package.rs:3365`
- part bodies in `package.rs:4429-4430`
- signature PEM and processing-instruction tests in `signature.rs:1747-1757`, `:2126`

`crates/oxml-opc/src` has no `include_bytes!` or `include_str!` fixture. With D1 corrected, a non-normalizing reader would therefore fail only A3's literal-read legs among the `oxml-opc` relationship tests, as `:243` states.

## Verified facts

- **Pin.** `git diff --quiet 972180c0 49753f76 -- crates docs/hld .claude/commands` is clean. At 49753f76, F-X311 is `done` in `docs/sprints/CURRENT_SPRINT.md:51` and `docs/sprints/BACKLOG.md:893`, so the dependency readiness text at `F-X312-design.md:170` is accurate.
- **Unchanged parts.** The root cause, escaping composition, attribute set, unchanged-bytes argument, F-X311 deltas, hash claim and acceptance rows A1 to A14 are unchanged from revision 2 and were verified in pass 1.
- **W1 to W4 and W6.** Their definitions and outcomes are unchanged and still discriminate as declared. W4 still passes A1 and A2, because `&#32;` reads as a space (`:243`).
- **New inventory rows.**
  - `chart_relationships_candidate` starts from `original.to_xml()` (`crates/rpptx/src/lib.rs:15333`), which returns the source for an unchanged opened set.
  - It splices retargets escaped with `quick_xml::escape::escape` (`:15404-15414`), so opened `&#9;` records keep their bytes.
  - It is applied to both the chart and the slide relationship sets (`:14997-14999`). The new values are internal part names.

## Not completed

- No build or test was run. W5's equivalence is established from the quick-xml 0.41.0 source, not from a mutant run.
