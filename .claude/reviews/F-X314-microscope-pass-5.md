# F-X314, all aspects, pass 5

**Reviewed**: the uncommitted working tree of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x314-claude`, Base 7f5f04e0. `git diff` has sha256 4d3fff77, equal to the frozen `F-X314.patch`. It spans 34 files, with 4741 lines added and 262 removed. `RUNS.json` is bb40ba13.

**Scope**: The worktree diff without `docs/hld/04-opc-and-packaging.md` still has sha256 f3a2e268, the same value as at passes 2 to 4. So the only change since 1ee19933 is the HLD 04 hunk. `logs/checks.json` entry `docs-pass4` records exit 0 for `prose_check` and `git diff --check`. The contract now includes INT clarification 4 (0487c379).

**Reviewer**: independent, did not write the code. No code or tracked file was changed. No cargo build or test was run.

**Verdict**: 0 defects, 0 smells, 5 nitpicks

## Pass 4 S3, closed

I checked the new sentence at `docs/hld/04-opc-and-packaging.md:171-180` against my pass 4 reader table. It now names exactly the readers that take the raw-text fallback:
- the repaired font readers (`run_properties.rs:1095`)
- the repaired `w:val` readers (`properties.rs:515`)
- style `w:name`, `w:basedOn`, `w:next` and `w:link` (`styles.rs:338-341`, `:2409-2412`)
- the paragraph property `w:pStyle` (`paragraph_properties.rs:986`)
- `w:rStyle` (`run_properties.rs:1080`)
- `w:tblStyle` (`table.rs:1049`)
- table caption and description (`table.rs:1063-1068`)

The sentence also states the cases that do not fall back:
- Style `w:aliases` is not modelled and is replayed byte for byte. It is rank 1, excluded by `style_scalar_rank` (`styles.rs:1977-1979`), and kept in `extra_xml`.
- An undecodable attribute of the `w:style` element itself refuses the part (`styles.rs:296`, `:2123-2125`).
- The other R1 readers refuse. The examples it names are correct: the comment reader (`comments.rs:445`), the numbering level `w:pStyle` (`numbering.rs:3334`, `:3460`, `:788-790`) and the fragment style closure (`crates/rdocx/src/field.rs:7133`).

The rest of the paragraph is unchanged and still accurate. That covers the namespace writer split, the R2 class and the table caption class.

## INT clarification 4, checked

- **`w:aliases`.** The rank, the `style_scalar_rank` admission and the `extra_xml` replay match source at the cited lines. The note that the A3 `w:aliases` value proves verbatim preservation, not decoding, is correct. The A3 expected write `<w:aliases w:val="A&lt;B"/>` equals its source bytes.
- **Numbering level `w:pStyle`.** `typed_leaf_value` with `decoded_and_normalized_value(..)?` at `numbering.rs:788-790` is reached from `:3334` and `:3460`, so the refusal stands. Only the paragraph property `w:pStyle` gains the fallback.

Both statements are accurate. Clarification 4 changes no acceptance observation.

## Defects

None.

## Smells

None.

## Nitpicks

These are carried from earlier passes, with no change. They may remain under the exit condition.

- N1, `crates/rdocx-oxml/src/text.rs:1016`: for a namespace URI holding a referenced tab, the Plan and Record root-merge paths can write different bytes.
- N2, `crates/rdocx-oxml/src/text.rs:5495`: a re-recorded `w:fldSimple` rewrites a literal tab in `w:instr` as `&#9;`.
- N5, `crates/rpptx/tests/integration.rs:18121`: the `xmlns:x` sub-leg is reached only on fixed.
- N6, `crates/rdocx/tests/integration_test.rs:38353`: the rich mail merge public route is not exercised.
- N7, `crates/rdocx/src/redaction.rs:1177`: neither these arms nor the facade namespace sites have a discriminating leg.

## Not found

- **Product and test code.** Nothing changed since pass 2. The pass 1 and pass 2 conclusions for correctness, contract, panics, ooxml, tests and structure stand.
- **F-X298 composition.** No change since pass 1. The composed tree still needs its own review and reruns, as pass 1 noted.
