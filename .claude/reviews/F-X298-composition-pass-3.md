# F-X298, composition, pass 3

**Reviewed**:
- Third merge `ad16c56f`, with parents `4f79cf9d` and canonical `b7592a36`.
- `COMPOSED3_VS_CANONICAL.patch`. Its sha256 `94746881...` equals `git diff b7592a36 ad16c56f`. `COMPOSE.md` is sha256 `d1744780...`.
- Runs 406 to 418 in `/Users/atulsharma/rdocx-temp-custody-20261112/s961-f298-impl-1`.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Item 1, D1 closed

`git show --remerge-diff ad16c56f` shows one file, `crates/rdocx/src/document.rs`, with two hunks:
- `:79445`: `both.identifiers.drawing_ids.insert(u32::MAX)` becomes `Arc::make_mut(&mut both.identifiers).drawing_ids.insert(u32::MAX)`, formatted over three lines.
- `:79486`: the same change for `drawing`.

There is no other hand change. This is the migration pass 2 asked for, in the same form as the Base tests at `:79270` and `:79301`. Each test document is local and freshly opened, so `make_mut` affects only that document's identifier owner. Any later staging clone shares the inserted id. The F-X315 test passes on the composed tree, 1 of 1 in run 414.

## Item 2, no other interaction

`git diff 8097f160 ad16c56f` compares the pass 2 trial tree against `4f79cf9d` and `7f5f04e0` with the merge commit. The only differences are the two D1 lines and the 12-line `b7592a36` record in `.claude/plans/F-X314-design.md`.

Every other auto-merged F-X315 hunk is therefore the one already reviewed in pass 2:
- The production image route at `crates/rdocx/src/field.rs:8468` to `:8471` calls `stage_embedded_image(...)?` and keeps F-X298's `Arc::make_mut(&mut document.identifiers).reserve_drawing_id()?`.
- The rest of the new test touches no body slot.
- The HLD 04 and HLD 10 sentences describe only the exhaustion error.

The F-X314 claim (`7f5f04e0`) and clarification (`b7592a36`) change only sprint and plan records. Canonical `sprint/s96.1` is still `b7592a36`, which is an ancestor of `ad16c56f`, so no further merge is needed.

## Item 3, run binding and attribution

**Binding.** Each run records `sha256_before` and `sha256_after` over 37 files.
- I checked runs 406, 407, 415 and 418 against `git show ad16c56f:<path>`. All 35 tracked files match, with before equal to after. The only two mismatches are the untracked review files from passes 1 and 2.
- Runs 406 and 407 record head `4f79cf9d` because the merge had not yet been committed. Their file hashes show they ran on the `ad16c56f` content.
- Runs 408 to 418 record head `ad16c56f`.

**Attribution.**
- **rdocx lib (415):** 2 failures, the issue430 split and the watermark test.
- **regression_test (416):** 7 failures, the same names as Base run 168.
- **integration_test (418):** 8 failures, the same names as Base run 169. Run 418a built the CLI first in fresh target 4, so the CLI precondition from pass 1 was met.
- **Run 417** failed with `os error 28` while compiling, so it was an environment failure and not a test result.
- **Layout (issue424):** carried from run 399 at `4f79cf9d`. Neither merge since then touched `rdocx-layout`.
- **Passing:** binding 45 of 45 (412), fx298 33 of 33 (413), fmt (406), workspace check (407), prose (408) and strict clippy (409).

So the failures are exactly the 17 Base failures plus issue424.

## Not found

- **correctness**: no auto-merged hunk mutates a body slot or bypasses a copy-on-write gateway.
- **contract**: the only hand change is the recorded mechanical migration. It makes no product decision.
- **panics**: none added.
- **ooxml**: no change.
- **structure**: no new trait, generic, wrapper, file or feature.
- **tests**: the F-X315 test still discriminates after the migration, because both legs insert into the document they hand to `mail_merge_rich`.

F-X298 composition is clean. It may proceed to scoped verification and integration. Python and the installed gate stay pending, as recorded in passes 1 and 2.
