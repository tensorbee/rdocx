# F-X398 lint correction source review, GLM pass 1

Verdict: 0 defects, 0 smells, 1 nitpick. The five physical lint correction sites are exact, confined to their declared regions, behavior preserving and fully invertible. The one nitpick is an evidence metadata count label inside the packet, not source. The packet is review-ready against its stated baseline, with strict Clippy clearance remaining prospective.

## Identity and independence

Reviewer is the OpenCode worker with model dgx/GLM-5.3-Flash-EXL3, implementing host opencode, session GLM A. I did not author F-X398, this candidate or any of its images. GLM B authored and sealed the packet under owner opencode. I wrote only this canonical review file. No source, test, plan, progress, run state, formatting, Cargo, process, target, executable, network or cleanup action occurred, and my paused F-X395 preparation was not resumed. This review is an independent gate. Historical Codex reviews remain immutable and are not substituted for it.

## Scope and authentication

Read the F-X398 handover first at the worker scratch packet `F-X398-lint-field-reassign-proposal1-20261125`. The manifest file itself hashes to the INT stated `48f0db22870bcb158800e77f35e64e3fd73333f7096d0bededb9dbafedb032fc`. All 16 ordinary members match their manifest bytes and sha256 values exactly, including before image `ad511cc06c606c855b1e3791ecc29a9c5a2e903315e88de7cc182cf389db5866` at 1861356 bytes and fixed image `737ae8b9aa0b7e31837afdb2b730aca671bf0651e5fb20b70630cd014b8662e2` at 1861578 bytes. `fixed-prerustfmt.rs` is byte-identical to `fixed-comparison.rs`.

The live worker tree is branch `work/f-x398-codex` at Base `b83aab4b3b83277147d55fbf47c0a7b3e4cd7f2b` with preserved legacy dirty carriers. This is a development worker baseline, not a published release, and carries no release claim. Live `crates/rdocx/src/comparison.rs` hashes exactly to the before image. All 13 live files in SOURCE-PINS.json match their pinned bytes and hashes exactly today. The five config5 entries are covered by the SOURCE-PINS overlap for the four pinned Cargo files plus the packet CONFIG.json, all verified exact.

Canonical basis: plan amendment `8eca2ae2` and plan rulings Q-S961-INT-1029, 1030 and 1031 in `.claude/plans/F-X398-design.md`. Each ruling matches the packet corrections one for one.

## Independent forward and inverse reconstruction

I recomputed the unified diff over the complete images independently of the packet. The forward reconstruction is byte-identical to FORWARD.diff at 3708 bytes with 6 unified hunks. The inverse reconstruction is byte-exact: its added lines equal the forward removed lines and its removed lines equal the forward added lines in order, and its 6 hunks mirror the forward hunks. Every changed line falls inside the seven region entries of diff-regions.json, with zero changes elsewhere. The five per-lint diffs partition the same edits.

## Site review, Q1029 type alias

The private alias `WholeNamespaceResolution` is inserted at fixed comparison.rs lines 3600 to 3601 between the `WholeNamespaceUse` enum and the function doc comment. The doc comment still attaches to `whole_namespace_uses` at fixed 3602 to 3604. The closure return at fixed 3623 becomes `Result<WholeNamespaceResolution>`, the same tuple type the registered diagnostic cites at before comparison.rs:3620. The name has zero occurrences in the before image, so no collision. The alias is module private with no visibility or API change. The three tuple destructuring consumers at before 3700, 3710 and 3748 are textually unchanged, shifted in the fixed image only by the two inserted alias lines to fixed 3703, 3713 and 3751, and destructuring is unaffected by the transparent alias. The separate `resolve` call at before 7817 is an unrelated local function.

## Site review, Q1030 conditional collapse

The registered diagnostic covers before comparison.rs:20056. In the before image the outer `else if !prefix.is_empty() || !expected.is_empty()` body contains only the inner `if required.insert(...).is_some_and(...)` error branch, so merging removes no statement. The fixed form at fixed 20059 to 20066 groups the `||` in parentheses and joins the insert check with `&&`. Short-circuit order is preserved: the outer condition is evaluated first, `required.insert` runs only when the original outer condition held, the `is_some_and` previous-value comparison and the exact error text `"whole copied root dependencies conflict"` are unchanged, and the else-if chain membership is retained. No namespace admission, raw authority or guard change exists in the hunk.

## Site review, Q1031 three struct-update initializers

The three registered sites at before comparison.rs:28676, 29026 and 29531 each replace `let mut x = SourceSnapshots::default();` followed immediately by `x.input_role = 0;` with a struct-update initializer naming only `input_role: 0` over `..Default::default()`. The struct at before comparison.rs:10632 to 10633 derives `Default` and its `input_role: usize` at 10637 makes the explicit 0 equal to the Default value, so every field keeps its exact Default value. All three sites sit inside the tests module starting at before 27921 under existing `#[test]` functions.

Scope completeness: the before image contains 16 `SourceSnapshots::default()` occurrences. Exactly the three corrected sites have an immediate field assignment. The other 13 pass the value as an argument, nest it under `..` in another initializer, or are followed by non-assignment statements, so the lint cannot fire there and no fourth site was silently left. The `mut` binding stays justified at all three corrected sites: `source.input_role = 1` and `.body` calls follow at fixed 28681 to 28683, and `checked_sources.body(...)` plus `input_role = 1` follow at fixed 29033 to 29036 and 29540 to 29543. No synthetic Source record, fixture or assertion change exists.

## Preservation and authorized change class

Across all five sites I found no behavior change, no assertion or expectation change, no raw or namespace authority change, no public API, visibility, trait, generic or framework addition, no new file or dependency and no lint suppression or allow attribute. The change class is exactly the lint-only correction the canonical rulings adopt.

## Qualification and restoration protocol

BATCH.json requires live comparison.rs equal to ad511 and source13 exact before any write, applies only comparison.rs, and restores the ENTIRE live comparison.rs to ad511 plus full source13 verification on every exit including success, failure and interruption before lane release. Because adoption is separate, returning live to the before state after qualification is the correct safe behavior, and there is no partial-restore path. The commands use the pinned cargo with `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, the unique F398 target, no shared `CARGO_TARGET_DIR`, no cargo clean and no saved binary inspection. The BATCH expectation labels mirror the registered ruling names, and the actual clearance outcome remains prospective. The recorded pinned rustfmt scratch evidence at PROOF.json was accepted as scratch-only evidence and was not rerun, because review mode prohibits execution.

## Nitpick

N1. The packet hunk count label is inconsistent with its own diff evidence. PROOF.json line 72 records `"diff_hunks": 7` and the handover line 19 states "All seven diff hunks", while FORWARD.diff contains exactly 6 unified hunk headers and the five per-lint diffs also sum to 6. The number 7 corresponds to the 7 region entries in diff-regions.json, where the Q1030 collapse is recorded as two regions. No byte, guard or semantic effect follows. Recommendation: INT may treat the label as a region count or correct the label before any reseal. Citation: `F-X398-lint-field-reassign-proposal1-20261125/PROOF.json:72`, `F-X398-lint-field-reassign-proposal1-20261125/HANDOVER.md:19`, `F-X398-lint-field-reassign-proposal1-20261125/FORWARD.diff:3`.

## Preserved scope and remaining work

No full feature verification or full microscope closure follows from this bounded source review. A full working GLM microscope over implemented and qualified source remains required after application and qualification. The M1-M7 recipe refresh is deferred and the six old recipes remain stale, HOLD and unrun. Historical evidence packets remain preserved. All findings are registered by INT, which allocates identifiers and assigns any repair.

End of this review pass.
