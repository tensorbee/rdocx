# F-X307, implementation, pass 4

**Reviewed**: the composition of the reviewed worker (source `bdb38c06`, handoff `20008c7e`) onto canonical `3839e847`. Since Base `f93cf5c4`, canonical has integrated F-X297, F-X305, F-X289 and metadata. The squash is staged and uncommitted in `/Users/atulsharma/Documents/projects/tensorbee/rdocx`. The staged diff sha256 is `6ab0ef68cbd4b8145b6d5d9fd3539e208d5586ca927e5ad65d65e3af1d956e0b`, byte-identical to `/private/tmp/s961-int-f307-1/STAGED_SQUASH.patch`. It has 16 paths and 2747 insertions and 38 deletions, including the handoff and the copied pass 1 to 3 reviews. Merged `crates/rdocx/src/document.rs` is 101113 lines, sha256 `aef8345615b0ce07a9881b62cd2202578fe7808beae4875c29526f0c9e7124f5`. Merged `crates/rdocx/src/redaction.rs` is sha256 `290f208df1920f9cc5feb47acd23f2033e2f21c3081e4fb27dc1c7882bc1ad81`. These merged files are byte-identical to the reviewed worker files: `crates/oxml-opc/src/package.rs`, `crates/rpptx/src/lib.rs`, `crates/rpptx-py/src/presentation.rs` and `crates/rdocx/src/html.rs`. Canonical did not change any of them after `f93cf5c4`. Contracts: the F-X307 plan and canonical `.claude/plans/F-X297-design.md` (426 lines, the exact four-reader receipt section at 252 to 330). Conflict evidence: `/private/tmp/s961-int-f307-1/document.rs.conflicted`. No cargo, rustc or rustfmt was run.

**Reviewer**: claude independent microscope subagent
**Verdict**: 0 defects, 0 smells, 5 nitpicks. The composition is correct. The whole-feature result from pass 3 stands.

## Defects

None found.

## Smells

None. S1, S2 and S3 remain closed.

## Nitpicks

These are retained from pass 3 with canonical line numbers. They are unaffected by the composition.

- **N2**, `crates/oxml-opc/src/package.rs:1201`, `set_part` retires the row before the map insert.
- **N4**, `crates/oxml-opc/src/package.rs:266`, the hand-written `Debug` duplicates the field list.
- **N5**, `docs/hld/04-opc-and-packaging.md:208`, an overlong line.
- **N9**, `crates/rdocx/src/document.rs:56988` and `crates/rpptx/src/lib.rs:32783`, the target `cfg!` list is copied.
- **N10**, `crates/rdocx/src/document.rs:56956`, the missing-file control checks the Unix-only message text.

## Not found

- **Conflict resolution.** The conflict sits in the `saves_as` ZIP fallback (`document.rs.conflicted:29382-29393`). HEAD had `saved_package(Some(&mut read_receipts))?.write_to(...)` for self and then other. The worker had `saved_package()?.write_to_buffer(...)`, written against the pre-F-X297 signature. The resolution (`document.rs` saves_as `_` arm) keeps both changes: `self.saved_package(Some(&mut read_receipts))?.write_to_buffer(&mut bytes)?`, then the same for `other`. This matches F-X297, which says "One ordinary saves_as creates the empty receipt and offers it sequentially to both real preparations" (plan 273-281). The four `saved_package(Some(` call sites are exactly HEAD's four, in both the fast reread arm and the ZIP arm. The schedule is unchanged: self prepares, then self writes, then other prepares, then other writes. The receipts are consumed only inside `saved_package` preparation, so the writer swap cannot affect which receipt is offered or hit. It also matches F-X307: both are fresh `Cursor::new(Vec::new())` buffers, so `write_to_buffer` takes its accelerated branch and emits canonical bytes identical to `write_to`. The equality result, `zip_written` accounting and error order are unchanged. Errors from preparation still precede writes.
- **Receipt `None` sites.** Every F-X307 site outside `saves_as` sits on a route where F-X297 requires `None`, and the composition does not change those arguments. `to_bytes_as` keeps `candidate.prepare_staged_output(None)` before its `write_to_buffer` and `validate_bytes`. `to_bytes` keeps `self.staged_current_output(None)`. The no-baseline `reopen_staged` branch takes no receipt. `validate_bytes`, `validate_document_bytes` and `validate_document_file` are reads, not preparations, and never touch `SavePartReadReceipts`. `validate_bytes` still mirrors the merged `from_bytes_with_limits` exactly: the same `from_opened_package(package, true, None)`.
- **No receipt bypass.** F-X297 receipt hits depend on the "same immutable Arc allocation" of parts from `get_part_shared` (plan 264-266). F-X307 never replaces, aliases or wraps part `Arc`s. Its rows hold separate compressed-archive `Arc`s, and its `set_part` and `remove_part` changes only prune those rows. So a receipt's hit or miss is unaffected. F-X297's debug `fx297_reference_save_order` keeps the generic `write_to` with `None`, as its cold-reference contract requires (plan 324-325). Its byte-equality comparison is unaffected, because both writers emit identical canonical bytes. No F-X297 or F295 test reads `end_package_work_observation`, so the raw-copy extent change cannot disturb their counters.
- **redaction.rs.** The auto-merge combines F-X297's `candidate.prepare_staged_package(None)?` (`redaction.rs:118`) with F-X307's unretained post-scan read (`:1743`). The two hunks are independent. The post-scan keeps its limits and error wrapper.
- **F-X289 styles.** The no-baseline reopen keeps its ZIP read through `from_bytes_with_limits`. The `from_package_reusing(..., self.styles_part_cache.as_ref(), None)` arm is untouched. F-X307 changes neither style part bytes nor `Arc` identity, so styles publication and the TOC field paths in `field.rs` do not interact. `field.rs:5410` still captures, as the plan's roster intends.
- **Merged-tree checks.** All runs in `/private/tmp/s961-int-f307-1/RUNS.json` exit 0 with the staged sha unchanged before and after: fmt, all-features check of seven packages including both CLIs and bindings, rpptx no-default, default-template only and render only (this closes the pass-3 cfg-combination gap), wasm32, oxml-opc lib all features (132 passed), and rdocx filters fx307 (1), fx297_ (5), f295_ (5), fx296_ (18), fx237 (5), issue289_ (12), styles_append_ (7) and toc (18, 1 ignored). `SUMMARY.json` was not present when this review was written.

## Not completed

- No cargo, rustc or rustfmt was run by this review. `SUMMARY.json` was absent, so the run outcomes come from `RUNS.json` and the per-run stdout.
- The merged-tree receipts do not run the rpptx lib suite or the full rdocx lib suite. rpptx F-X307 sources are byte-identical to the reviewed worker, and canonical only added a `parallel` feature in `crates/rpptx/Cargo.toml`.
- The final-composition debt listed in pass 3 remains pending: integration, CLI, doctest and Python suites, the fx220 corpus tests, any non-aarch64-macOS runtime, the hash harness and `/verify`, the F286 overlay, and the RSS and timing gates.
