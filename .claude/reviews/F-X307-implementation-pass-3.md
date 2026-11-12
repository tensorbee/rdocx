# F-X307, implementation, pass 3

**Reviewed**: this affected pass covers pass-2 S1 and everything its fix touches, in the uncommitted worker diff `git -C /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x307-claude diff`, branch `work/f-x307-claude`, Base `f93cf5c4`. The diff has 11 files, 2463 insertions and 33 deletions, sha256 `7df4f93e9cb5e99ff9865fb5c7bfd39485b8b1c46bde45f71de5c7b414dee3dd`. That is byte-identical to `WORKTREE_FULL.patch`. `FEATURE.patch` is `dc45b2f2...` and `PIN_UPDATE.patch` is `ffb15d47...`. The refreshed `FINAL_CHANGED_SHA256` matches all 11 current files.

| File | Lines | sha256 |
|---|---|---|
| `.claude/plans/F-X307-design.md` | 619 | `ef112d48ae0efb977ff8de64a2d6809293f896981573c7368644c06881746f89` |
| `crates/oxml-opc/src/package.rs` | 6684 | `ef62a59206f09973ff89dfce86666042122eaafe360811ee99153a62cee6df47` |
| `crates/rdocx/src/document.rs` | 99573 | `66c2d11add5df3fa1fc97cfd6e8ed4d53f264defd0ed31c5313617148a8da651` |
| `crates/rdocx/src/html.rs` | 6328 | `1fe46c5d797b1b8e0bd3ce0186f0bd0d52e73af71204081c703e0ad6ad380a88` |
| `crates/rdocx/src/redaction.rs` | 2268 | `72ba6304867f598ee865fdfa97f5a5d830afbb9288eea465ad851b6fa0ed315e` |
| `crates/rpptx-py/src/presentation.rs` | 6027 | `97f11f1d12fd3658b19c7990dc4db74164af66c7a189dd6d205d184a7fea4508` |
| `crates/rpptx/src/lib.rs` | 47026 | `ba25744923a609a5ef654b230b903377d58e7d57845f919297e85c85537c798b` |
| `docs/hld/03-architecture.md` | 3845 | `261343d465ac47a1b381bd3bdc176d436a28b86a15f4a55318d1d89842343952` |
| `docs/hld/04-opc-and-packaging.md` | 2864 | `f4c6fcf23c67cf77d98396c5f59960ca475a249595f9a1a2f4f455f578b22fb5` |
| `docs/hld/12-testing-strategy.md` | 5524 | `0146048d28db68ced597103def02f06bdd9be3ddccbfddb268d4b7790f5257fa` |
| `docs/hld/15-build-and-toolchain.md` | 1558 | `36f6ecb8d3e36bd90f120d582ce427d8803f3d7887af3588c9ac5fa5e34f2061` |

Receipts read: `RUNS.json` runs 084 to 104, the mutant diffs for runs 088 to 091 and their outputs, run 094 stderr and the pass-2 remediation checkpoint in the worker progress file. I inspected the bundled `crates/rpptx/assets/default.pptx` entry metadata read-only with Python `zipfile`. No cargo, rustc or rustfmt was run.

**Reviewer**: claude independent microscope subagent
**Verdict**: 0 defects, 0 smells, 5 nitpicks. S1 is closed. Whole feature, across passes 1 to 3: 0 defects, 0 smells, 5 nitpicks, so the microscope exit condition is met.

## Defects

None found.

## Smells

None. S1 is closed (see Not found). S2 and S3 were closed in pass 2.

## Nitpicks

- **N2**, retained. `crates/oxml-opc/src/package.rs:1201`, `set_part` retires the row before the map insert, where the plan says after. There is no observable effect.
- **N4**, retained. `crates/oxml-opc/src/package.rs:266`, the hand-written `Debug` duplicates the field list.
- **N5**, reopened. `docs/hld/04-opc-and-packaging.md:208` is a new 131-character line next to wrapped lines. The pass-2 S1 edit reintroduced it.
- **N9**, retained. `crates/rdocx/src/document.rs:56372` and `crates/rpptx/src/lib.rs:32783` copy the qualified-target `cfg!` list from `compressed_archive_backing_request_bytes`. This is test-only.
- **N10**, new. `crates/rdocx/src/document.rs:56340`, the missing-file control asserts the OS message substring "No such file", which is the Unix wording. It would fail on Windows, although no CI job runs these debug tests there today (`.github/workflows/ci.yml:1204` runs only SemVer on Windows). It also checks a substring instead of comparing against the old `validate_document_read(OpcPackage::open(...))` error. The error is identical by construction (see Not found), so this affects portability, not correctness.

Closed this pass: **N7** and **N8**. The sentinel rationale is corrected in the progress checkpoint. A source comment at `package.rs:1628-1631` now marks the data-start and central-start predicates as defensive and keeps the live sentinel. The plan's D-F307-3 now records the eight-row `end_package_work_observation` change (`.claude/plans/F-X307-design.md:616-619`). N1, N3 and N6 remain closed.

## Not found

- **Word validators.** `validate_document_bytes` (`document.rs:96825-96831`) now calls `from_reader_with_limits_unretained` with `UNBOUNDED`. That is what `OpcPackage::from_reader` did before, minus capture. `validate_document_file` (`:96834-96843`) inlines `OpcPackage::open` exactly: `std::fs::File::open(path)` mapped by `OpcError::from`, as the `?` conversion in `OpcPackage::open` (`package.rs:518-521`) did, then the same unretained read. `validate_document_read` sees the same `Result<OpcPackage, OpcError>` variants, so the reports and errors are unchanged, including the missing-file `Io` path. The carrier asserts equal byte and file reports, the missing-file error and zero capture on both routes. Mutants 088 and 089 each fail with 8 captures.
- **`Presentation::from_bytes_unretained`.** At `lib.rs:4183-4189` it is `from_read_package(OpcPackage::from_reader_with_limits_unretained(Cursor::new(bytes), UNBOUNDED)?)`. That is exactly `from_bytes` (`:4176-4178`) with only the reader entry point swapped. It is private and called only at the `refresh_autofit` staged reopen (`:5112`) and the `add_default_notes_master_in_place` template read (`:10332`).
- **cfg gating.** The helper is gated `any(default-template, render)`. `refresh_autofit` is `cfg(feature = "render")` (`lib.rs:5012-5013`). `add_default_notes_master_in_place` carries the same `any(default-template, render)` gate as the helper and as `DEFAULT_TEMPLATE` (`:171-172`). So the helper is compiled exactly when at least one caller is compiled, under no-default, default-template only, render only, default and all-features. That rules out both a missing-function error and a dead-code warning. wasm32 checks (run 099) and both bindings (run 098) pass.
- **Control reaches both paths.** `fx307_autofit_and_notes_template_reads_capture_nothing` strips the notes master from a byte-reopened deck and asserts `notes_master` is `None` before and `Some` after `set_notes_text`, so the template read runs. It then sets `ShapeAutofit` with enlarged runs and asserts `update.changed` for the Shape owner, so the staged reopen runs.
- **The exact count of 26 is sound.** In debug builds `checked_commit` (`lib.rs:8340-8350`) repeats each commit on a clone with `parsed = None`. That routes through `reopen`'s ZIP branch `Self::from_bytes` (`:8326`), which captures every ordinary part once. The expectation is `deck.package.parts.len()` on the retaining target, not a literal. Neither operation changes the part count after `set_notes_text`. The count also depends on every ordinary part passing eligibility, which holds because these are canonical writer output. Mutant 090 shows 52 = 26 + 26, so the extra staged-reopen capture is discriminated. The expectation is tied to debug `checked_commit` internals, but a change there fails loudly rather than passing silently.
- **Template mutant 091.** The writer's claim is correct. All 39 `default.pptx` entries are Unix with external mode `0o600`, the 1980 timestamp, no extra and no comment. The readback `options()` therefore carries `external_attributes(0o600 << 16)`, while `written_entry_options` requires `0o100644 << 16`. The eligibility prefilter declines every entry before `enter_package_work(6)`, whichever reader is used. `docProps/thumbnail.jpeg` is also Deflated against the Stored policy. The switch at `:10332` is an equivalent mutant today. It is harmless and protects a regenerated asset.
- **HLD04 list.** `docs/hld/04-opc-and-packaging.md:203-209` names Word `to_bytes_as` and MHTML validation, the Word byte and file validators, the PowerPoint read-back fallback and save comparison, the autofit staged reopen, the default-template notes master read, redaction post-scans, PowerPoint file validation and the Python theme source read. That matches every switched call site. It keeps the ZIP fallback reread capturing, as plan line 269 requires.
- **Remaining production reads.** `field.rs:5410` (template fragment import) still captures. The plan's caller roster treats it as a real bound read before capture, so it is not an S1 site. The other `from_bytes` sites I checked keep their documents or are test or diagnostic code: `comparison.rs:1575`, `rpptx/src/embedded.rs:541`, `rpptx/src/lib.rs:8326` in release, `html.rs:4345`.
- **Run 094.** The failure is pre-existing by construction. `crates/rpptx/tests/integration.rs` and `crates/rpptx/Cargo.toml` are unchanged against Base (`git diff --quiet f93cf5c4`). All 15 errors are `never used` items declared in that file. Their use sites are in the same file under feature gates that default features leave off. Nothing this branch changes can alter that lint set. The gate's all-features clippy (run 093) and rpptx default `--lib` clippy (run 101) pass. Base itself was not linted in the receipts.

## Not completed

- No cargo, rustc or rustfmt was run by this review.
- No receipt builds rpptx with `--no-default-features` or with exactly one of `default-template` and `render`. The cfg argument above is source-only.
- Still pending for the feature as a whole: integration binaries, CLI, doctests and Python suites. Also the fx220 corpus tests, any non-aarch64-macOS runtime, the hash harness and full `/verify`, the F286 overlay composition, and the RSS and timing gates. The plan declares these as final-composition debt.
