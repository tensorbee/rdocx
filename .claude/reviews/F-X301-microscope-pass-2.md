# F-X301, microscope, pass 2

**Reviewed**: the uncommitted worker diff in
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x301-claude`, HEAD
`983d8b4e`. 35 files, 3,530 insertions, 395 deletions. `git diff` hashes to
sha256 `001e29d26a20...7e625f`, identical to the custody
`F-X301-candidate.diff`. Pass 1 reviewed `3f148675`. Compared with it, the
remediation changes ten files: `oxml-layout` `font.rs` and `output.rs` (doc
examples only), `rdocx-layout` `engine.rs` (tests and one formatting move) and
`input.rs` (doc examples only), `rdocx/src/document.rs` (one new test),
`rdocx/src/epub.rs`, `rpptx/src/html.rs`, `rpptx/src/lib.rs`,
`rdocx-html/src/emitter.rs` and `docs/hld/12-testing-strategy.md`. No
`oxml-pdf` file changed, so the reopen trigger in the F-X306 composition note
at 695c76c1 (`fx301_repeated_image_layout`, the
`fx301_decoded_images_share_records_keep_occurrence_objects` assertions, the
memo and its route) is not hit.

**Contract**: `.claude/plans/F-X301-design.md` at the canonical root,
including clarification revision 2 (bfb11dfe) and the F-X306 composition note
(695c76c1).

**Verdict**: 0 defects, 0 smells, 2 nitpicks

## Runs performed for this pass

All runs used fresh target dirs under `/private/tmp/s961-f301-rev2-*`,
toolchain 1.97.1, `--offline --jobs 2`, and `--locked` inside the workspace. A
separate target was used for a `git archive 983d8b4e` Base export. All of them
have been removed.

| Run | Exit | Result |
|---|---|---|
| `cargo check -p rpptx --no-default-features --features render,digital-signatures` | 0 | No `Cow` error and no unused `Ordering` import. Two dead-code warnings at `rpptx/src/lib.rs:23466` and 23760 |
| `cargo check -p rpptx --no-default-features` | 0 | |
| `cargo check -p rpptx-cli` | 0 | |
| `cargo clippy -p rpptx-cli -- -D warnings`, candidate | 101 | Only `add_unstyled_shape` (lib.rs:23466) and `unstyled_preset_member` (lib.rs:23760) never used |
| Same clippy, Base export | 101 | The same two lints at Base lines 23431 and 23725 |
| Probe crate, path dependencies on the worktree, four old-usage examples, `cargo check --examples --keep-going` | 101 | Exactly one error per example. E0308 `expected Arc<[u8]>, found Vec<u8>` at the `data` expression for `ImageData`, `FontFile` and `PositionedElement::Image`. E0599 no method `push` on `Arc<[u8]>` |
| `cargo test -p oxml-layout --doc -- FontFile PositionedElement` | 0 | 2 compiling twins, 2 `compile fail ... ok` |
| `cargo test -p rdocx-layout --doc -- ImageData` | 0 | 1 compiling twin, 2 `compile fail ... ok` |
| `cargo test -p rdocx-layout --lib -- fx301_ fx281_picture_owners` plus the three F-X300 L5 to L7 names | 0 | 12 passed, including `fx301_one_shot_entry_points_start_cold`, the extended fx281 control and L5, L6 and L7 |
| `cargo test -p rdocx --lib -- document::tests::fx301_ epub::tests::fx301_` | 0 | 2 passed |

## Pass 1 findings

- **D1, closed.** `crates/rpptx/src/html.rs:3` now imports `Cow`
  unconditionally, and the `default-template` gate is back on `Ordering` at
  lines 4 and 5, as at Base. The pass 1 reproduction command now exits 0 with
  no error or import warning, and `rpptx-cli` with its normal features checks
  clean.
- **S1, closed.** `crates/rdocx-layout/src/engine.rs` gains
  `fx301_one_shot_entry_points_start_cold`. It runs the four one-shot lower
  entry points twice each beside a warm reused Engine and asserts cold registry
  work on every call. `crates/rdocx/src/document.rs:81079`,
  `fx301_native_engines_start_cold_stay_separate_and_hold_replaced_bytes`,
  covers several cases through the identity of the result's picture Arc.
  - Bundled reuse is the contrast.
  - The normal Engine starts cold and keeps its own base, and the bundled base
    is preserved.
  - One-shot caller-font and deterministic layouts start cold.
  - A staging clone, a reopened document and a new document start cold.
  - A one-shot measurement leaves both Engine slots and the bundled base.
  - A same-length replacement misses the retained base.
  - A held result keeps its bytes through replacement and document drop.

  The identity premise holds. Every Native call builds its input with
  `Arc::from(data)` (`document.rs:55108`, 55176). A registry hit therefore
  returns the base's earlier allocation and a cold build returns the current
  one. The normal-Engine leg is gated on `system-fonts`, which is in rdocx's
  default features (`crates/rdocx/Cargo.toml:20`). The old-usage half of A6 is
  four `compile_fail` doctests: `crates/rdocx-layout/src/input.rs` lines 71
  and 78, `crates/oxml-layout/src/font.rs` line 37 and
  `crates/oxml-layout/src/output.rs` line 385. Each has a compiling twin that
  differs only in the migrated expression.
- **S2, closed.** The fx281 control now asserts all of the following.
  - The literal document order (body, anchor, cell, watermark) beside sorted
    membership.
  - Equality with a fresh Engine's order.
  - Cold work, then zero registry work, across two layouts.
  - Two measurements served by the same base, one in the default header scope,
    after which the next layout's order is unchanged.
  - The REF retry order with zero work.

  Mutants R4 (capture shared through the base, log 094) and R5 (owner list
  sorted, log 095) are killed in this control.
- **Nitpicks.**
  - **Closed.** `/// Simple base64 encoding.` is back on `base64_encode` at
    `crates/rdocx-html/src/emitter.rs:654`.
  - **Closed.** The CRC fold counters now increment once per runtime table
    lookup inside each loop, and the vacuous bit-step cells are gone. R6 and
    R7, a runtime bitwise fold, are killed only by that count (logs 096 and
    097).
  - **Closed.** The overlay wording in HLD 12 is corrected.
  - **Accepted.** The cycle control carries a comment on its reorder limit. The
    reasoning is sound: the publication fit excludes the index charge, so a
    reorder can only decline an install the settled tail allows.
  - **Still open.** The restart-install wording nitpick from pass 1 remains, as
    N2 below.

## Writer claims tested

- **compile_fail doctests name no error code.** Stable rustdoc does not check a
  code, so none is named. Logs 089 and 090 record E0308 three times and E0599
  once when the four blocks are flipped to plain examples. My own probe crate,
  which compiles the same four snippets against the worktree crates, gives the
  identical errors, one per snippet, each at the intended expression. Combined
  with the passing twins, each block fails for the intended reason.
- **The normal-feature `rpptx-cli` clippy failure predates this story.**
  Confirmed by running both trees. The two lints are the same at Base and at
  the candidate, and the diff has no hunk near either function. Their only
  non-test callers are `crates/rpptx/src/html.rs:2332`, inside `impl Importer`
  gated at line 1910, and the gated `odp` module, both unchanged by the diff.
  This is not an F-X301 finding.
- **R2 is "equivalent" on Native routes.** Not exactly. See N1. The suite has
  no gap, because R2's mutated source is byte-identical to R1's (same mutated
  sha256 `d49202e0` in `MUTANTS.json`), and R1 kills it in
  `fx301_one_shot_entry_points_start_cold` (log 091).

## Defects

None.

## Smells

None.

## Nitpicks

- **N1** `.claude/scratch/F-X301-progress.md:123` (worker tree). The R2
  equivalence reason, "Every Native route sets a defined pair permission on
  its fresh Engine, and that setter drops the seeded registry", is not true for
  every document. `Document::word_open_type_pair_permission` returns `None` for
  an unsupported or duplicated `compatibilityMode` (`crates/rdocx/src/document.rs:30063`)
  and for a duplicated or unrecognised `enableOpenTypeFeatures`
  (`document.rs:30073` and 30075). `FontManager::set_optional_gpos_pair_kerning_permission`
  is a no-op when the value equals the fresh default `None`
  (`crates/oxml-layout/src/font.rs:1553`). For such a document a seeded
  registry would survive the setter and serve a fresh Native Engine. R2
  survives only because the Native control uses a default document, whose
  permission is `Some(false)`. Record R2 as "not killed by the Native control,
  killed by R1 as the same source" in AS_BUILT rather than as an equivalent
  mutant.
- **N2** `crates/rdocx-layout/src/engine.rs:6852`, carried from pass 1. The
  restart install still keeps its old predicate and retires the registry
  afterwards, rather than adding registry terms to the install comparison as B2
  words it. The outcome is equivalent. One AS_BUILT line covers it.

## Not found

- **Correctness and contract**: nothing new from the remediation. Production
  source changes are limited to the `html.rs` import line, the CRC counter
  placement under `#[cfg(test)]` (`rpptx/src/lib.rs`, `rdocx/src/epub.rs`) and
  doc comments. Every pass 1 "not found" conclusion about production behaviour
  still applies to unchanged code.
- **Tests**: every new control passes in my runs, and each pass 1 smell now
  has a discriminating mutant recorded (R1, R2b, R2c, R3 to R7). The F-X300 L5
  to L7 controls still pass.
- **Panics, ooxml, structure**: nothing new. No new type, trait, module, file
  or feature.
- **Prose**: `scripts/prose_check.py` reports 0 violations on the five changed
  HLD files.
