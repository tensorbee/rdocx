# F-X299, implementation, pass 2

**Reviewed**: Affected delta after pass 1, in the worker /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex at HEAD a06cef28c8a9fd87258e72529a61125631e91f2d.

- **Delta.** /private/tmp/s961-f299-s1-fix-1/S1.patch touches two files and only test code.
  - crates/rpptx/src/lib.rs gains 49 lines inside A3 and one marker line changes. The file is now 46461 lines, SHA256 bd41d165f1e250d410f0633d40ba04355879ba30735a9d2d8dd63a641bb74a08.
  - crates/oxml-opc/src/signature.rs gains one 84-line test in its existing `mod tests`. The file is now 2682 lines, SHA256 bad62c843e11fa989ac8f5508e70e9bcd215ce2ba70313ba1a35906001dc43d6.
- **Base for the delta.** The pre-fix copies under s1-pre hash to 3d5a8e7a (the lib.rs I reviewed in pass 1) and 2c9e0c5f (`git show HEAD:` signature.rs). Fresh diffs against the current files show only the S1.patch hunks: 50 changed lines in lib.rs and 84 added lines in signature.rs.
- **Full diff.** The current full diff hashes to cf11d0c2e784ecaa0da6028c6e14586709f68dbd3b16bc6cda16607308aebb9d, equal to FEATURE.patch. PRE.patch is 465d150b, the pass 1 subject. The stat is 12 files, +1782/-427. The other ten files keep their pass 1 hashes, as recorded in every RUNS.json row. `git diff --check` exits 0.
- **Receipts read.** RUNS.json rows 01 to 15, their stdout and stderr, the four mutant diffs, lib.rs.unmutated (bd41d165) and package.rs.unmutated (55595920).

**Reviewer**: claude independent microscope subagent
**Verdict**: 0 defects, 0 smells, 4 nitpicks

I ran no cargo, rustc, rustfmt or product code. Git use was read-only.

## Defects

None found.

## Smells

None found. S1 is closed, as described under Not found.

## Nitpicks

- N1 (retained from pass 1). `crates/rpptx/src/lib.rs:33434`, PPT A6's 2-slide versus 6-slide axis rejects no plausible wrong implementation, because the old count was already size-invariant (`[[8, 8], [8, 8]]`). The discriminator is the 8 to 4 count at lib.rs:33469.
- N2 (retained from pass 1). `docs/hld/03-architecture.md:3087`, "only after their last fallible step" overstates `append_picture`, which keeps `self.owner_data_mut(owner)?` at lib.rs:12817 after publishing at lib.rs:12815 to 12816. The call cannot fail in practice.
- N4 (retained from pass 1). `.claude/plans/F-X295-design.md:332` still describes one nested package clone, while the adapted predicate expects `[0, 0]` at lib.rs:43824. F295 lines 365 to 370 allow this, so completion should record the superseded row.
- N5 (new). `crates/oxml-opc/src/signature.rs:2555`, the `changed_work[0] == 2` half of the count pins the skip only by luck of map order. The changed package has two part sets, the as-read `/word/document.xml` and the duplicate `/word/other.xml` (signature.rs:2519). `part_rels` is a `HashMap` with per-instance random order, and `validate_graph` stops at the first failing set. So an implementation that never skips would also count 2 whenever `/word/other.xml` iterates first, and the assertion's message, "skips only the as-read set", holds only about half the time. The correct implementation is deterministic (root plus changed set equals 2 in any order), so the test is not flaky. None of the four mutants reverts the skip. The skip itself stays deterministically pinned by package.rs:1860 and 1922, so this costs nothing beyond the signing-path claim.

Pass 1's signing nitpick (`signature.rs:195` with plan:277, the third bullet in pass 1) is closed by the new control. I gave it the ID N3 here and it is not carried forward.

## Not found

1. **S1 closed. A3 really exercises `staged_package(false)` and publishes nothing.**
   - **The setup gives the intended refusal.** The source deck is `original`, the issue403 deck. The test clones its package, removes only the core-properties package relationship, keeps the part at `DEFAULT_CORE_PROPERTIES_PART` (`/docProps/core.xml`, lib.rs:173), writes the ZIP and reopens it. `core_properties_mut` (lib.rs:6489) sets `core_properties_dirty`. That meets every condition of the `staged_package` collision gate at lib.rs:5660 to 5670: dirty, no core relationship, and the part present. The gate runs before the package clone at lib.rs:5672. A preliminary `to_bytes` confirms the same `CorePropertiesPartCollision`, so the fixture premise is checked before the claims.
   - **Three refused calls.** These are a no-hit `try_replace_text`, a no-hit `try_replace_all_expected` and a two-pair cascade that hits "text". The production bodies are unchanged at lib.rs:6350 to 6390. The candidate refusal comes from `candidate.staged_package(false)?` at 6354 and 6387, before `*self = candidate`.
   - **Nothing published.** `unchanged_slides_since(&invalid_held)` maps every slide to itself, the package parts are equal, and the deck still refuses on `to_bytes`. A cascade candidate that leaked would change slide record pointers, so it would fail the first of these checks.
   - **The mutants hit exactly the new lines.** M1 deletes line 6354, and receipt 04 panics at lib.rs:33150:58. That is unmutated 33151, the no-hit `try_replace_text(...).unwrap_err()`, shifted by the deleted line. M2 deletes line 6387, and receipt 06 panics at 33155:18, which is unmutated 33156, the no-hit `try_replace_all_expected` `.unwrap_err()`. Receipt 05 shows the old positive control still passing under M1, which confirms that before this fix nothing rejected the mutant.
2. **The signing control reaches `validate_graph` before signing material and pins the first error.**
   - `OpcPackage::sign` (package.rs:974) clones a candidate and calls `create_signature` (signature.rs:190). Its first statement is `package.validate_graph()?` at signature.rs:195, ahead of `signing_material_der` and the certificate and key parsing.
   - The test passes `b"not a certificate"` in both refusal cases. The valid subject shows that this input alone gives `InvalidSigningCertificate`. So `InvalidRelationship` from the changed-duplicate case (signature.rs:2523) and the root-duplicate case (signature.rs:2534) proves the graph error comes first.
   - Each refusal leaves parts, package relationships and every part set unchanged.
   - The as-read subject then signs and verifies `cryptographically_valid`.
   - Counts `changed=[2, 3]` and `root=[1, 2]` match the source: root plus the changed set before the error, versus the root alone.
   - M3 removes the root check (package.rs:1129), and receipt 08 fails at the root assertion (signature.rs:2536). M4 makes every part set skip, and receipt 09 fails at the changed assertion (signature.rs:2525).
   - The module is `#[cfg(feature = "digital-signatures")]` (oxml-opc lib.rs:15 to 16). Every signing run passes `--features digital-signatures`, and run 12 checks rpptx with that feature.
3. **The mutants are real and isolated.**
   - All mutant runs used cwd /private/tmp/s961-f299-mutant-wt-1 with target /private/tmp/rdocx-s961-f299-claude-mutant-target-1, separate from the worker and from /private/tmp/rdocx-s961-f299-claude-impl-target-1. The mutant directory no longer exists, so its custody rests on the receipts.
   - **One mutation per run.** Each run's recorded hash row differs from the unmutated tree in exactly one file: lib.rs d75a2cbd for M1, a389234e for M2, package.rs c4684ba1 for M3 and a4598dbd for M4.
   - **Clean baselines.** The unmutated controls 03 and 07 ran on bd41d165 and 55595920 and passed. The tree was back to those hashes for 07 after M1 and M2.
   - **The worker was untouched.** Every worker row from 01 to 15 keeps the final hashes, and the current worker diff equals FEATURE.patch.
4. **No product code changed.** The delta adds test code only. No production function, signature, public item, HLD file or new file changed. The F-X299 production diff reviewed in pass 1 is byte-identical. All pass 1 Not found points 1 to 11 carry forward unchanged, with test line numbers after lib.rs:33121 shifted by 49.
5. **Nothing else broke in the recorded runs.**
   - **Formatting and checks.** rustfmt check (10) and default and digital-signatures `--all-targets` checks (11, 12) exit 0. Their warnings are the old unused items in rpptx tests/integration.rs.
   - **Clippy.** All-features clippy with `-D warnings` (15) exits 0.
   - **Batches.** Batch 13 runs oxml-opc with digital-signatures: 5 of 5 pass, including F295's package clone predicate. Batch 14 runs rpptx: 13 of 13 pass, with markers equal to pass 1 plus `no-hit-invalid-source=refused`.

## Not completed

- No execution by this review. The receipts were read, not re-run.
- Unchanged from pass 1: the full rpptx lib (with the corpus), integration tests, `--no-default-features`, the WASM check, Word consumers, Python binding consumers, the hash harness, `/verify` and the final union gates.
