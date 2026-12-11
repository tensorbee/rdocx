# F-X299, old-baseline-source-transport, pass 1

**Reviewed**: Worker /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex at HEAD a06cef28c8a9fd87258e72529a61125631e91f2d. `git diff` touches three files with 434 insertions and 6 deletions: crates/oxml-opc/src/package.rs (+93), crates/oxml-opc/src/relationship.rs (+26 -6) and crates/rpptx/src/lib.rs (+315 -1). I also read the three FORMAT-*.patch files, before-format/, FORMAT.json, format-check-1/ and both SOURCE_MAP.json files. Controller /private/tmp/s961-f299-claude-baseline-1/run-old-baseline.py, SHA256 b51fc2d3eededd861d1f5158c4945386c9e41a938e36984ff0a1ef2566507244 as read, which matches the expected value. It is 120 lines and unexecuted. Neither baseline-1/ nor /private/tmp/rdocx-s961-f299-isolated-target-1 existed at review time.
**Reviewer**: claude independent source and transport reviewer subagent
**Verdict**: 1 defect, 1 smell, 4 nitpicks

Pins I checked read-only by hashing files: PRODUCER_REQUEST.json ad949b24ff8faa77c72f2edf3680c0bb8b75b02aca36ec040bf76d8e9698ba9d, COHORT.json fd0e6eca88681b542f75c2f836438be8725aefa6cd7da2c547e2f82a8398f609, packet SOURCE_MAP.json 509abe1acfc1613c1ba00ed638cb8d9ee51f43c092097c80050f442a880341a3 and new SOURCE_MAP.json 9a146bfe0c0eafb594467c418e13e4131d3f6372c055991bcc3d1f7956bbbcbe. All four equal the constants at run-old-baseline.py:49-51. I ran no cargo, rustc, rustfmt, controller or product code.

## Defects

### D1, the rpptx positive control cannot pass on old code because its picture-refusal premise is false
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex/crates/rpptx/src/lib.rs:32729`

`fx299_existing_fallbacks_keep_refusals_and_noop_source` calls `original.shapes_mut(0, &[]).unwrap().add_picture(...)` at lib.rs:32729-32740. It passes the bytes `\x89PNG\r\n\x1a\nF299 distinct invalid` with explicit `Some(Emu(100))` width and height. At lib.rs:32741-32744 it then asserts that the call failed, with the message "new unsupported picture must refuse through actual staged path".

On the current source, nothing on that path refuses this input:

- `ShapesMut::add_picture` at lib.rs:23415-23452 runs `append_picture`, `refresh_connector_attachments` and `validate_owned_part`.
- `append_picture` at lib.rs:12729-12780 calls `picture_dimensions`. That function returns early at lib.rs:21620-21622 whenever both sizes are `Some`, so `ImageFormat::sniff` and `probe` never run.
- `MediaStore::insert` at lib.rs:3108 is infallible.
- `validate_owned_part` at lib.rs:8162-8179 only serializes the slide XML.
- `refresh_connector_attachments` at lib.rs:44827-44867 has no picture rule.

Existing tests prove that this exact input shape succeeds:

- `fx209_selected_scheme_image_closure_and_fresh_master_images_are_real` at lib.rs:34222-34234 unwraps `shapes_mut_at(..).add_picture` on a junk PNG with both sizes given.
- `fx209_part_owned_shape_edits_persist_and_refuse_atomically` at lib.rs:34872-34886 does the same.
- The cohort's own subject builder at lib.rs:32460-32470 unwraps an identical junk PNG through the deck-level path, which shares `append_picture`.

So `failed` is false, and the test panics at lib.rs:32741 before it prints `F299_CONTROL_PASS complete-fallback` at lib.rs:32748-32750. The controller would classify COHORT case 5 as `unexpected` (run-old-baseline.py:101-103) and stop at line 114. Cases 6 and 7 (both oxml-opc) would never run. The batch therefore cannot produce the 6 RED plus 2 PASS cohort, and its single observed result would be a fixture-premise failure, not evidence about old fallback behaviour.

What a correct control would reject: a COW implementation that publishes a failed candidate's picture metadata into the live deck. To keep that check, the refusal needs an input that actually refuses. Two options are an unprobeable PNG with at least one size `None` (`UnavailablePictureDimensions` from lib.rs:21628) or a non-image payload with a size `None` (`UnsupportedPicture` from lib.rs:21624). The surrounding atomicity assertions at lib.rs:32745-32747 can stay as they are.

## Smells

### S1, signal handling regresses from the proven sibling and can orphan a child inside the owned target
`/private/tmp/s961-f299-claude-baseline-1/run-old-baseline.py:33`

The controller installs no SIGTERM handler. The sibling installs one at /private/tmp/s961-f297-current-green-1/run-green.py:24-25. Children start with `start_new_session=True` (line 31). A SIGTERM to the controller therefore kills Python with no traceback, no excepthook record and no COMPLETE.json, while cargo or the test binary keeps running in its own session and keeps writing into the newly owned target and into baseline-1/*.stdout.

The grace path at lines 37-39 also catches only `subprocess.TimeoutExpired`. A second KeyboardInterrupt during the 30 second `wait(timeout=30)` skips the SIGKILL branch and leaves the child running. That is the exact gap the sibling's pass 2 recorded as N7 and its pass 3 fixed with `except BaseException` at run-green.py:38-40.

Neither gap can produce a false success, because no COMPLETE.json with `outer_exit: 0` can be written. The cost is unrecorded interruption and an unreaped writer inside the target the controller claims to own.

## Nitpicks

- `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex/crates/rpptx/src/lib.rs:1333`, `FX299_FORCE_OLD_IMPORT_MAX` is gated only by `cfg(test)`, but its only reader and writer is the test at lib.rs:32634, which is gated `cfg(all(debug_assertions, feature = "default-template"))`. A `cargo test -p rpptx --release` or `--no-default-features` build would emit a never-used static warning. The flag is inert on the old algorithm, as HANDOFF says. The reference run at lib.rs:32663-32667 is just a second old run today.
- `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex/crates/oxml-opc/src/package.rs:1892`, the parsed-uniqueness RED counts only `validate_ids` entries and inserts. The plan at .claude/plans/F-X299-design.md:276-278 asks to count skipped HashSet work and also actual complete comparisons and counter scans. `is_as_read` at relationship.rs:730 has no counter. That is enough for the old baseline, but the matching GREEN observation still has to be added.
- `/private/tmp/s961-f299-claude-baseline-1/FORMAT.json:16`, "post_check: cargo fmt --all --check exit0" is a claim string with no retained raw output, PID or wait exit. The failed pre-check does have one, at format-check-1/. The argv at line 5 also records a bare `rustfmt` rather than the pinned absolute path. I independently confirmed the post-format source content (see Not found), so this is only an evidentiary gap.
- `/private/tmp/s961-f299-claude-baseline-1/run-old-baseline.py:118`, COMPLETE.json writes `work_RED: 6` and `positive_PASS: 2` as constants instead of the observed counts. That is harmless today because `good` at lines 116-117 requires exactly those counts for `outer_exit: 0`.

## Not found

**A1, the formatting delta is inert and scoped.**
- Both maps hold 4647 rows with the same key set. Exactly three rows differ, the three owner files. The before-format copies hash to the packet map values 4acc1386, 8650c1d3 and 4d3003b8. Every current worker file matches the new map.
- package.rs and relationship.rs are identical after all whitespace is removed.
- For rpptx lib.rs, after whitespace is removed and `,)` and `,}` are normalized, the only residual is the brace pair around the `is_some_and(|transform| { .. })` closure body at lib.rs:32593-32595. Every hunk in FORMAT-crates_rpptx_src_lib.rs.patch is line wrapping, trailing commas or that brace pair, and no string literal changed.
- No repository rustfmt.toml exists, and no other file changed. So the formatter run touched only the owner files, even if the stable rustfmt ignored `skip_children`.

**A2, production behaviour is unchanged.**
- In non-test builds, relationship.rs:741-768 keeps `HashSet::with_capacity` and `.all(|relationship| ids.insert(..))` with the same short-circuit, the same `Ok` and `Err(OpcError::InvalidRelationship)`, and the same order.
- lib.rs:11047-11061 keeps `.map(|slide| slide.id).max().unwrap_or(255).max(255).checked_add(1)` with `SlideIdExhausted` in the same place.
- The test-build counters only increment a thread-local when it is `Some`, so other tests, other threads and every non-test path are unaffected. The `expect` overflow arms cannot fire in practice.
- The new statics (relationship.rs:152-156, lib.rs:1330-1334) are `cfg(test)`. Parsed::of and the remaining production code are untouched.

**A3, ordering and discriminators for the six REDs.** In every RED, every semantic assertion precedes the marker `eprintln!`, and the work assertion is the last statement. The marker text contains the COHORT `required_marker`, and only the work assertion message contains `F299_WORK_RED`. Per case:

- **package-clone** (lib.rs:32475). On old code, `Presentation` clones its `OpcPackage` by value. The non-empty minimum `String` key gets a fresh allocation, so the RED fires on the stated reason. With the plan's `Arc<OpcPackage>`, the clone shares the key and the test passes. It rejects an implementation that still deep-copies package metadata on clone.
- **media-clone** (lib.rs:32496). `MediaStore` is `Clone` with `HashMap<MediaId, Vec<MediaEntry>>` (lib.rs:3027-3031), so the bucket `Vec` reallocates on old code. The test asserts the payload `Arc` is already shared and that the bucket is not empty, which rules out an empty-`Vec` dangling-pointer false pass. It passes under `Arc<MediaStore>`. It rejects a deep media metadata clone.
- **field-carry** (lib.rs:32520). Parsed::of clones the carried `Vec` (lib.rs:1372). Its success, equal-new-miss and refusal premises hold on the scanner at lib.rs:32044-32046, which checks attributes and so refuses the duplicate `id`. It passes once field IDs are `Arc<Vec<String>>` and the existing `field_ids(..) -> Option<&[String]>` signature is kept. It rejects a carry that copies vectors, and its `invalid_parsed` assertions reject caching an error as empty.
- **master-lookup** (lib.rs:32563). `layout_and_master` returns an owned `CT_SlideMaster` clone (lib.rs:9588-9610), so the children pointers differ. The test asserts the children are not empty, and every use compiles against the borrowed `&CT_SlideMaster` signature in the plan at line 232. It rejects a lookup that still clones the master. The retained-error branch rejects a borrowed version that loses the stored `Err` text.
- **bulk-import** (lib.rs:32634). Old `copy_slide_from_in_place` rescans the growing `slide_ids` for every copy (lib.rs:10690 calls it three times). That gives 2+3+4=9 visits against the expected 5, which is the plan's n+m unit (plan lines 337-339). The sparse IDs [900, 1701, 1702, 1703, 1700] reject a cached maximum that skips reading the actual inserted ID.
- **parsed-uniqueness** (package.rs:1855). Old `validate_graph` (package.rs:1125-1134) checks root plus two part sets, giving [3, 2] against [1, 0]. It passes when the as-read skip (plan lines 258-266) applies to the two parsed sets while the fresh root is still checked. It rejects both "no reuse" and "root skipped too", which would give [0, 0].

**A3, the oxml-opc positive control passes on old code.** I traced `fx299_changed_root_and_role_errors_keep_full_authority` (package.rs:1904) through the source:
- The `is_as_read` transitions use the counter rule at relationship.rs:730-739 (`next_id` 3 against `next_relationship_number(1)`).
- The duplicate set refuses in both `validate_ids` and `validate_graph`.
- The stray `/` owner is not `written_as_is` (package.rs:1309-1318, the empty segment). So unedited `reread` takes the write fallback at package.rs:712-728 and produces `DuplicatePartName("_rels/.rels")`, the same result the existing test at package.rs:3925-3949 gets for the edited copy.

**B, transport. Each requirement is met.**
- **Prerequisite stops.** Hash pins, cohort shape, the inherited-environment rejection and target absence are all asserted before any filesystem effect (lines 49-56). The check, each producer, each list and each case stop on a nonzero exit or a failed guard (lines 29, 45, 70, 75, 89, 114).
- **Wrapper, child and semantic outcomes stay separate.** `actual_wait_exit` is saved in `finally` before the stdout and stderr hashes and the after guard (lines 42-44). The PID is saved before wait (line 32). OUTCOMES carries the classification separately, and COMPLETE carries `outer_exit`. The process exit matches COMPLETE on every path, through `stop`, `_hook` or line 120.
- **Target custody.** The target is created now with `exist_ok=False`, its device and inode are recorded at line 58, and every guard compares them and rejects a symlink (line 25). The output directory is created with `exist_ok=False`.
- **No old artifact reuse.** A new target, `fresh: false` and the requirement that the executable sit under the resolved target (line 83) together exclude any F295 or F296 artifact. The retained copy is re-hashed (line 85), and both listing and cases run that copy.
- **Artifact predicate.** I applied it to the real records. In /private/tmp/s961-f296-composition-runtime-preparation-1/composition-1/producer-oxml-opc.stdout, `oxml_opc` has kind and crate_types `[lib]`, features `[default]`, profile `opt_level "0"`, `debug_assertions true`, `test true`, an absolute src_path ending in crates/oxml-opc/src/lib.rs and a non-null executable, for exactly one hit. In producer-rpptx.stdout, `rpptx` has features `[default, default-template, render, system-fonts]` and the same profile shape, for exactly one hit. The non-test `oxml_opc` dependency record there has `test false` and `executable null` and is excluded. Records without a `target` key are short-circuited by the `reason` test.
- **Membership.** The `: test` suffix parse matches the real `--list` format, and each cohort name must appear exactly once. A missing `render` or `default-template` feature would therefore stop the run at membership.
- **Classification.** It matches the real libtest shapes in s961-f297-missing6-continuation-4/predecessor-1/case-*.std* and composition-1/case-00.stdout.
  - A RED needs exit 101, `running 1 test`, the named start line, the marker before the single `panicked at`, `F299_WORK_RED` after it and the libtest FAILED summary with 0 passed, 1 failed and 0 ignored.
  - A positive needs exit 0, the marker and the single-pass summary.
  - A semantic panic before the marker, a second panic, or a work panic without the fragment all classify as `unexpected`.
- **Guards.** The full 4647-row source map, every pinned tool, every pinned config path and the target are checked before and after every child and once more at the end.
- **Environment.** The child environment is built from scratch from PRODUCER_REQUEST `required_environment` with HOME, PATH and TMPDIR inside baseline-1. Argv for the check, producers, list and cases equal the request exactly.
- **Writes.** The only writes are baseline-1/, the new target, Cargo's usual `~/.cargo` lock and test temp files under baseline-1/tmp.
- **False success.** I found no path to `outer_exit: 0` without 6 genuine REDs, 2 genuine PASS results and passing final guards. A correct run should not crash.
