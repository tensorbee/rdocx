# F-X307, implementation, pass 2

**Reviewed**: this pass covers the pass-1 remediation in the uncommitted worker diff `git -C /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x307-claude diff`, branch `work/f-x307-claude`, Base `f93cf5c4`. The diff has 11 files, 2303 insertions and 29 deletions, sha256 `34471a106381f5053aa39350e61738d0e96cae8eb223cbfae67253fcb06f8de5`. It differs from `WORKTREE_FULL.patch` (`7d7c6e35...`) only by the D-F307-3 paragraph that was appended to the plan after the patch. `FEATURE.patch` is `be6bca5a...` and `PIN_UPDATE.patch` is `473d1f10...`. `FINAL_CHANGED_SHA256` matches every current file except the plan.

| File | Lines | sha256 |
|---|---|---|
| `.claude/plans/F-X307-design.md` | 616 | `db8f161f5bb48fc783b08e424b39ca2b52987561f36124ca4de3d3fb9975ff35` |
| `crates/oxml-opc/src/package.rs` | 6680 | `11d8f7675e3d887cccba1b09518cc12494b8279441b43878852d9e39980fda66` |
| `crates/rdocx/src/document.rs` | 99533 | `2c5bfc7ca8d3e426dfb144c4d3158b65566259a5b44880c6d8b59bd73e25604c` |
| `crates/rdocx/src/html.rs` | 6328 | `1fe46c5d797b1b8e0bd3ce0186f0bd0d52e73af71204081c703e0ad6ad380a88` |
| `crates/rdocx/src/redaction.rs` | 2268 | `72ba6304867f598ee865fdfa97f5a5d830afbb9288eea465ad851b6fa0ed315e` |
| `crates/rpptx-py/src/presentation.rs` | 6027 | `97f11f1d12fd3658b19c7990dc4db74164af66c7a189dd6d205d184a7fea4508` |
| `crates/rpptx/src/lib.rs` | 46918 | `5f0ce281eaeaaa2eafaa623bb84e4f0fb8fe81e1978c46b35f305d2ae1101a6b` |
| `docs/hld/03-architecture.md` | 3845 | `261343d465ac47a1b381bd3bdc176d436a28b86a15f4a55318d1d89842343952` |
| `docs/hld/04-opc-and-packaging.md` | 2863 | `5df67c456daeca5de512baaa4763259397c5b111f9a68f77649d31f9ba5aac05` |
| `docs/hld/12-testing-strategy.md` | 5524 | `0146048d28db68ced597103def02f06bdd9be3ddccbfddb268d4b7790f5257fa` |
| `docs/hld/15-build-and-toolchain.md` | 1558 | `36f6ecb8d3e36bd90f120d582ce427d8803f3d7887af3588c9ac5fa5e34f2061` |

Receipts read: `RUNS.json` runs 048 to 083, the mutant diffs and `mutate.sh`, and the outputs of runs 050, 053, 062, 063 and 064. I also read the pass-1 remediation checkpoint in the worker progress file and the locked zip 9.0.3 source cited below. No cargo, rustc or rustfmt was run.

**Reviewer**: claude independent microscope subagent
**Verdict**: 0 defects, 1 smell, 5 nitpicks

## Defects

None found.

## Smells

### S1, retained and narrowed, discarded reads that still pay capture
`crates/rdocx/src/document.rs:96797`, `crates/rdocx/src/document.rs:96802`, `crates/rpptx/src/lib.rs:5101`, `crates/rpptx/src/lib.rs:10321`

The remediation is correct for every site it switched (see Not found). Three production read sites still build a package, drop it, and pay the full capture: raw copy, canonical recompression and audit of every eligible part.

- The public Word validation API, `validate_document_bytes` (`document.rs:96797`) and `validate_document_file` (`document.rs:96802`), still calls `OpcPackage::from_reader` and `OpcPackage::open`. It passes the package by value to `validate_document_package`, which returns only a `ValidationReport` (`document.rs:96774-96778`). D-F307-3 names "Word validation" as a discarded read, and the PowerPoint counterpart `validate_presentation_file` was switched (`lib.rs:3266`). So the Word public validators are the clearest remaining case, and the behaviour now differs between the two formats.
- PowerPoint `refresh_autofit` writes the whole staged deck and reopens it with `Self::from_bytes(bytes.get_ref())` (`lib.rs:5101`). The candidate exists only to feed `autofit_inventory` and is dropped at the end of the block. These bytes are canonical output, so every eligible part is recompressed.
- `add_default_notes_master_in_place` reads `DEFAULT_TEMPLATE` (`lib.rs:10321`) only to copy the notes master, theme and resources. The template package is small, so the cost is minor.

None of these changes output or errors. The open risk is the same as in pass 1: a deferred timing gate with read-side capture cost on paths that keep nothing. Either switch them or record them against D-F307-3 as deliberately capturing.

## Nitpicks

- **N2**, retained from pass 1. `crates/oxml-opc/src/package.rs:1201`, `set_part` still retires the row before the map insert, where the plan says after. There is no observable effect.
- **N4**, retained from pass 1. `crates/oxml-opc/src/package.rs:266`, the hand-written `Debug` still duplicates the field list.
- **N7**, new. `.claude/scratch/F-X307-progress.md:54` gives an incorrect reason why the sentinel mutant (run 066) cannot decide. Under zip 9.0.3 a `0xFFFFFFFF` central offset does not require a ZIP64 extra. `header_start` is the raw 32-bit field (`zip-9.0.3/src/read/mod.rs:226`) plus the archive offset (`:236-239`). Only a ZIP64 extra that is actually present overrides it (`src/extra_fields/extra_field.rs:255-257`). So an entry at physical offset exactly `0xFFFFFFFF` with no extra reaches `u32::try_from(header_start) == Ok(u32::MAX)`. Its central bytes 42 to 46 would then equal `original_offset`, and only `original_offset == u32::MAX` at `package.rs:1631` declines it. That check is live, but it needs an archive of 4 GiB or more to discriminate, so having no fixture is reasonable. The other two claims are correct. `central_start < directory_start` (`package.rs:1630`) can never decide, because `central_header_start` is the stream position while iterating from `dir_info.directory_start`, and that same value becomes `dir_start` (`src/read/zip_archive.rs:228-247`, `:366`). `data_start != expected_data` (`package.rs:1628`) is redundant with the local 30-byte comparison while the reader is unchanged, because zip computes `data_start` from the local name and extra lengths (`src/types.rs:166-180`). It could decide only if the underlying file changed between the capture read and the audit read. These are plan-mandated, cheap, output-neutral defensive predicates, so they are not worth a smell. The progress rationale for the sentinel should be corrected, and a comment marking the two redundant checks as defensive would help a reader.
- **N8**, new. `crates/oxml-opc/src/package.rs:437`, the doc-hidden, debug-only public `end_package_work_observation` changed its returned row array from six rows to eight to carry capture row 6 and raw-copy row 7. D-F307-3 records only the new `from_reader_with_limits_unretained`. The changed signature is absent from release builds, so the strict SemVer check is unaffected. It is still a public signature change not named in the decision. No caller outside the new F-X307 tests exists today.
- **N9**, new. `crates/rdocx/src/document.rs:56343` and `crates/rpptx/src/lib.rs:32772` copy the qualified-target `cfg!` list from `compressed_archive_backing_request_bytes` in two more places. If the production target list changes, the facade tests drift silently until their zero-count branch fails. This is test-only.

Pass-1 nitpicks closed: N1 (the `is_xml_entry` doc comment is restored at `package.rs:1869` and the backing function has its own comment), N3 (`fx307_bounded_scratch_seek_end_and_overwrite` covers End high-water, overwrite, negative refusal, exact fill and overflow), N5 (the HLD04 and HLD15 lines are wrapped) and N6 (`FINAL_CHANGED_SHA256` is refreshed, and only the later D-F307-3 plan append differs).

## Not found

- **S1, shared body.** `from_reader_with_limits` (`package.rs:550`) and `from_reader_with_limits_unretained` (`:558-562`) both call `read_with_limits` with the same reader and limits. `retain` is read once, at `package.rs:789`, after the whole mandatory body. Every read, limit, error and return path is shared code. `fx307_unretained_read_matches_mandatory_read` checks canonical, bad CRC, lying size and part limit. It compares outcomes, error strings, `same_package_as`, parts and output bytes, mandatory work rows 0 to 5 and extents, zero capture slots and zero row 6. It also ties retained row 6 to the capture-attempt slot.
- **S1, switched callers really discard.** Word `validate_bytes` (`document.rs:28172`) matches `from_bytes`, which is `from_bytes_with_limits(UNBOUNDED)`, then `from_opened_package(package, true, None)`. It is used by `to_bytes_as` (`:28208`) and MHTML (`html.rs:1713`), and both drop the result. The PPT read-back fallback's only callers drop it: `same_package_as` at `lib.rs:4502-4503` and `candidate.saved_package_read_back()?` at `:13017`. `validate_presentation_file` returns only issues. The redaction post-scan keeps its limits and error wrapper and returns `()`. The rpptx-py theme source keeps `UNBOUNDED` and lends the package to `apply_theme(&package, ...)` before dropping it. Source rows could never transfer through that borrow anyway.
- **S1, ZIP reread fallback.** It still calls `Self::from_reader(bytes)` (`package.rs:989`), so it captures, as plan line 269 requires.
- **S1, mutation REDs.** Run 050 swaps `validate_bytes` back to the retaining reader and fails "the validation read captures nothing" with 8 attempts. Run 053 does the same for the PPT read-back and fails with 25. Run 051 is the honest first attempt, which did not reach the fallback. It was repaired with `parsed = None` before run 053.
- **D-F307-3.** The method is additive, `#[doc(hidden)]` like `reread` (`package.rs:964`) and `same_package_as` (`:1101`), and reached through the existing `rpptx` re-export. It differs semantically only in skipping capture. HLD04 and HLD12 describe it. It is consistent with the decision text.
- **S2, closed.** `fx307_physical_audit_offset_and_range_controls` opens all three archives through the mandatory reader. Prepended junk with relative offsets declines all three rows, with three audit declines, through the central offset comparison. The adjusted-offset positive control retains all three. Stored data running 20 bytes into the central directory passes canonical equality and declines only through `data_end > directory_start`. Run 062 (offset mutant) and run 063 (data-end mutant) fail on exactly those assertions.
- **S3, closed.** Both facade carriers observe real package work. Opening captures (row 6), `to_bytes` and `to_bytes_as` raw copy (row 7), and validation or comparison reads capture zero, outside the target gate. Runs 050 and 053 show 8 Word and 25 PowerPoint raw copies, each equal to the eligible entry count.
- **Correctness, panics and ooxml.** No new unchecked arithmetic, indexing or XML change in the remediation. Row 6 is entered after the budget pre-check and left once per attempt. Row 7 nests inside the existing entry row 2.

## Not completed

- No cargo, rustc or rustfmt was run by this review. Receipts were consumed after inspecting assertions, inputs and mutant diffs.
- Still pending from pass 1: integration binaries, CLI, doctests and Python suites. Also the fx220 corpus tests, any non-aarch64-macOS runtime, the hash harness and full `/verify`, the F286 overlay composition, and the RSS and timing gates.
