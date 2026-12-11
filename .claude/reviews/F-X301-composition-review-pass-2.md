# F-X301, composition, pass 2

**Reviewed**: fix commit bc6db5b9 ("F-X301, keep the F-X308 caller-only registry control live after composition") and handoff-only HEAD 65fbe367 on `work/f-x301-claude`. The fix is one file, `crates/oxml-layout/src/font.rs`, with 15 insertions and 1 deletion. `git diff bff8a037 bc6db5b9` hashes to 87926ebe, which equals custody `COMPOSITION-FIX-1.diff`. I also reviewed the merge-tree of current canonical `sprint/s96.1` 2fa1bdd6 with `work/f-x301-claude`, tree ecc671ff (`git merge-tree --write-tree` exit 0).
**Verdict**: 0 defects, 0 smells, 0 nitpicks

Line numbers are in tree ecc671ff. Against pass 1's tree 84400fa9, that tree differs under `crates/`, `scripts/`, `Cargo.toml` and `Cargo.lock` only by this fix. Canonical moved from f32b593f to 2fa1bdd6 through plans, reviews, trackers and `docs/hld/14` only.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Pass 1 findings

### S1, closed
`crates/oxml-layout/src/font.rs:5112-5129`, `crates/oxml-layout/src/font.rs:4556`

The leg now asserts that the seeded row exists and removes it (`:5112`). It resets the thread-local fallback counter, looks the face up, and then asserts that the counter equals `originals[0].len()` (`:5119-5124`). After that it asserts the registry is still cold (`:5125-5129`).

Reaching the fallback does prove that the registry decision ran. The caller manager holds one single-face source, so the same-source scan in `font_data_for_face` finds no other row and yields `None`. `shared.or_else(bundled)` (`:4556`) then always calls the `bundled` closure, whose first call is `registered_bundled_ordinal(data)`. The fallback copy runs only if that closure returns `None`. So a counter equal to the payload length means `registered_bundled_ordinal` was called on an unseeded caller source and found nothing, and the next assertion checks that the call left the registry cold. The counter is thread-local, and the cold child runs with `--test-threads=1`, so no other test can add to it. The later assertion `!Arc::ptr_eq(&selected, &caller_bytes)` (`:5215`) still holds, because `caller_bytes` is now a fallback copy.

The leg cannot tell M05 apart from a mutant that deletes the registry lookup altogether, because the fallback is reached either way. That is M07, and the later first-selection and process-owner legs kill it. The noninitialization rule this leg owns is fully exercised.

Independent runs on an export of tree ecc671ff, with my own target:

- F-X308 M05 (`REGISTRY.get()?` replaced by `registry()` in `bundled_fonts.rs`), whole `oxml-layout --lib`: 166 passed, 1 failed. The failure is `fx308_builtins_are_exact_and_lazily_owned` with "caller-only lookup and an invalid ordinal must not create built-in roots", RED where pass 1 saw 167 passed.
- Control for vacuity, `fx308_builtins` filter. I kept M05 and put the seeded row back after the removal, which simulates the leg answering from a seeded row again. It is RED at the new assertion with "the unseeded lookup passed the registry decision to the fallback", left 0, right 635996. If a future change makes the leg vacuous again, the leg itself now fails.
- Both mutated files were restored, and `cmp` against the tree blobs confirmed them byte-equal before the clean runs counted.

### N1, closed
`crates/oxml-layout/src/font.rs:5265`. The overlay leg adds `assert!(Arc::ptr_eq(&overlay_data.data, &overlay.data))`, which pins caller-slice sharing on a manager with the bundled fonts loaded. It passes on the composed tree.

### N2, closed
Custody `COMPOSITION.md:5-9` now lists only F-X316, F-X304 and F-X308 as arriving with the merge. It records that F-X300 ec008c7b is in Base and that line 3 of the merge message is left as recorded. The handoff carries the same correction. Changing the merge message would need a history rewrite, so leaving it is right.

### N3, closed
`crates/oxml-layout/src/font.rs:4681-4683`. The comment now says the counter holds the bytes of the unseeded fallback copy and that built-in faces never reach it. That is accurate, because any built-in face is registered through `register_bundled_faces`, which creates the registry, so `registered_bundled_ordinal` returns `Some` for it.

## Scope of the fix

The fix diff touches only `#[cfg(test)] mod tests` in `font.rs`. It has one doc comment on a test-only thread-local, three statements and one assertion in the caller-only leg, and one assertion in the overlay leg. No product line changes. The commit after bc6db5b9 changes only `.claude/handoffs/F-X301-ready.md`. The hash harness on tree ecc671ff reports 49 entries match.

## Handoff

`git show work/f-x301-claude:.claude/handoffs/F-X301-ready.md` passes `scripts/sprint_workflow.py validate-handoff` (ok, 983d8b4ed5be..bc6db5b9d3bf). Head bc6db5b9 is an ancestor of 65fbe367, and only the handoff changes after Head. The handoff describes composition review pass 1 accurately: sha256 ea09f1de, 0 defects, 1 smell and 3 nitpicks, the cause of S1, and the follow-up commit with diff sha256 87926ebe. It says that pass 2 is pending. It names canonical ed05c5b1 as merging without conflict. Canonical is now 2fa1bdd6, and the two commits since ed05c5b1 touch no file under `crates/` (`git diff --stat f32b593f 2fa1bdd6` lists only plans, reviews, trackers and `docs/hld/14`). The merge-tree with 2fa1bdd6 also exits 0, so the statement still holds for product source. The writer's M05 record, log 175 `MUTANT-C1-F-X308-M05-registry-get-or-init`, exits 101 on the whole lib suite, matching my run.

## Runs, tree ecc671ff

These ran on a `git archive` export at `/private/tmp/s961-f301-comp2-export` with its own target at `/private/tmp/s961-f301-comp2-target`. The toolchain was 1.97.1 with `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` and the oracle bin first on PATH.

- `cargo fmt --all --check`, exit 0.
- `cargo clippy -p oxml-layout --all-targets --all-features -- -D warnings` and the same with `--no-default-features`, exit 0 with no warnings.
- `cargo test -p oxml-layout --lib`: 167 passed, 0 failed, 1 ignored.
- `cargo test -p oxml-layout --no-default-features --lib` with fx301, fx308 and fx300: 9 passed.
- The M05 mutant and the vacuity control above: both RED as described.
- `python3 scripts/hash_harness.py --check`: 49 entries match.

Both paths were removed with `rm -r` afterwards, and a glob for `/private/tmp/s961-f301-comp2-*` matches nothing.

## Not found

- correctness: no product change in the fix.
- contract: the F-X308 caller-only rule (`F-X308-design.md:173` and `:375`) is exercised again on the composed tree, and the F-X301 plan is untouched.
- panics: only test assertions were added.
- structure: no new item, file, feature or helper.
- tests: the fix discriminates M05, and it also fails if the leg becomes vacuous again.
