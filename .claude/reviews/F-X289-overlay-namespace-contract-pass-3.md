# F-X289, overlay-namespace-contract, pass 3

**Reviewed**: `/private/tmp/s961-f289-overlay-namespace-proposal-1/PLAN_AMENDMENT.md` revision 3, sha256 `b0457a5fd1f9ea7b1aa750da481c8e6542cd8ac6123d9d5ee87e49482fd9eaf5`. I diffed it against revision 2 (`PLAN_AMENDMENT.v2.md`, sha256 `4d7ee12531afff7e58c6f2c9a9651b5fd3a3d0e870d48e854d40ef64264fc0d3`) and against `F-X289-overlay-namespace-contract-pass-2.md`.

Sources reread:
- Worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x289-codex` at HEAD 4979305e plus its dirty tree, in `crates/rdocx/src/field.rs` and `crates/rdocx-cli/src/commands.rs:2097-2118`.
- `/private/tmp/s961-f289-public-original4-preparation-4`: `SOURCE.json` (sha256 `a69122c0...2288`, 4674 rows), `run-public.py:139-153`, `run-public.py:338`, and from `attempt-1` the files `ADMISSION.json`, `CLI_ARTIFACT.json`, `WHEEL.json`, `RUNTIME_INPUTS.json`, the `rdocx-cli` binary (sha256 recomputed as `9f174cba4e5320f093718137cea18477d0e21e7a0cf5c98eede6fe8f7265331f`) and `273-toc-merge0-styled0/first-rebuild.docx` (sha256 `a5278e21...8408d`).

The only computation was read-only hashing, which compared every `SOURCE.json` row with the current worker files. No cargo, product binary or test was run.

**Reviewer**: claude independent contract reviewer subagent
**Verdict**: 0 defects, 1 smell, 2 nitpicks

## Prior finding status

| ID | Status | Evidence in revision 3 |
|---|---|---|
| D1 | Closed (pass 2) | Unchanged in revision 3. |
| D2 | Closed | The exemption question is decided from source with no exemption change. The `keep_end_root` reasoning matches field.rs:12638-12643, 12657-12673 and 12718-12734. Reclassifying author-written `<w:tabs xmlns:w=...>` is explicitly not authorized. The behavior for an entry-count change in the source is stated as unchanged and out of scope. A17 is now a stability control, GREEN before and after. Its rejected implementation, a repair that rewrites the inserted tabs root on repeat, is observable as a rebuild 1 versus rebuild 2 byte difference, because field.rs:13240-13268 retains the source tabs tags. The S2 residual for the exemption branch is gone ("No scan classification or topology changes"). |
| S4 | Closed, with a residual in the new S6 | Synthetic rows go to field.rs tests. The exact four go to the installed public carrier. Pre-repair references are pinned by a fresh pre-repair CLI before any source change. The way the cross-check is specified is raised as S6. |
| S5 | Closed | Fixtures (a) to (d) carry the alias, scope and q-only constraints, and the observable now includes byte-unchanged retained tabs tags as proof the branch was reached. Because of that proof, any fixture that misses 13116 fails loudly instead of passing through the old fallback. One construction detail for (d) is raised as N7. |
| N4 | Closed | Completion metadata records the change against the completed F-X213 overlay. |
| N5 | Closed | The runs at 12678-12681 are "regenerated on every rebuild from the same inputs". |
| N1, N2, N3, S1, S2, S3 | Closed (pass 2) | Unchanged. |

## Defects

None.

## Smells

### S6. The merge0-styled0 cross-check compares a whole-package digest with a member digest, and a mismatch has no specified disposition

The amendment pins each pre-repair reference as "each output document.xml hash". It then requires that "the existing retained merge0-styled0 first rebuild (a5278e21) must equal its new reference". But `a5278e21` is the sha256 of the whole `first-rebuild.docx` package, which the Python carrier saves (`crates/rdocx-py/tests/test_core.py:19250-19255`). The new reference is a `word/document.xml` member digest from a CLI output written by `publish_document` (`crates/rdocx-cli/src/commands.rs:2100-2101`). Read literally, these can never be equal, so the gate always fails. Even a package-to-package reading compares ZIP containers from two different save paths, and A18 does not promise those are identical. The cross-check should compare the `word/document.xml` member extracted from the retained `first-rebuild.docx` with the CLI output's `word/document.xml`, and record both member digests.

The cross-check is the only empirical bridge between the CLI path and the public carrier. Both reach the same native operation, `Document::open` then `Document::rebuild_toc` (commands.rs:2099-2100, and the Python binding at `crates/rdocx-py/src/document.rs:16963-16968`). Both use deterministic layout inside the rebuild (field.rs:3455), so the `system-fonts` feature in the CLI build (`CLI_ARTIFACT.json` features) does not enter page numbering. The Python route, however, goes through a Conservative candidate and its own install and save. The amendment does not say what happens if the bridge fails. In that case the CLI references are not valid substitutes for the other three inputs, and another pre-repair public producer capture would be needed. That consequence should be written down, and the amendment should also say how the carrier receives the four reference digests (for example, as preparation-successor inputs bound in its manifest).

## Nitpicks

### N6. Pin the CLI reference producer by digest and recheck the source map at capture time

The binary is genuinely a fresh pre-repair build of the current F-X289 source:
- `CLI_ARTIFACT.json` records `fresh: false` at the cargo level, but also `predecessor_cli_reused: false`, `actual_build_exit: 0` and the owned target `/private/tmp/rdocx-s961-f289-public-target-4`.
- Its manifest path is the worker's `crates/rdocx-cli/Cargo.toml`, and its sha256 `9f174cba...331f` matches the retained binary.
- `source_map_sha256` `a69122c0...2288` is shared with `ADMISSION.json` (worktree head 4979305e, `fresh_producers` wheel and cli) and `WHEEL.json`, and it equals the sha256 of `SOURCE.json`.
- I hashed all 4674 `SOURCE.json` rows against the worker tree today. 0 changed, 0 missing, and `git status` shows no untracked files.

The amendment, however, identifies the binary only by path and the phrase "built from the current F-X289 source". That phrase becomes false the moment the running worker edits a source file. Pin the binary sha256 `9f174cba...331f` and source map `a69122c0...2288` in the contract. Also require the capture record to show the 4674-row map still matching, or the capture to precede the worker's acknowledgment-gated first source change. The build is a debug DEV profile, which is fine for raw XML bytes but worth recording.

### N7. Fixture (d) needs Word-qualified stop attributes or an empty tabs root

In fixture (d), `w` is not bound to the WordprocessingML URI. Unprefixed attributes do not take the default namespace. So a natural stop such as `<tab val="right" leader="dot" pos="100"/>` under `<tabs xmlns="W_NS">` has attributes in no namespace. They fail the `owned_fact` test (field.rs:12898-12910) and set `blocks_replacement` inside a tab stop (field.rs:12911-12917), so the paragraph falls back before 13116. The reach proof would catch this as a RED, so it is not a silent pass. Saying that (d) uses stops whose attributes carry an alias prefix bound to the WordprocessingML URI, or an empty tabs root (handled at field.rs:13238-13245, 13266-13267), saves the implementer one cycle.

## Not found

- **CLI path equivalence.** The CLI and public-carrier paths reach the same first rebuild. `toc_rebuild` opens, calls `rebuild_toc` and publishes (commands.rs:2097-2101). `rebuild_toc` is the only entry to `rebuild_toc_reporting_rebuilt` (field.rs:3391-3398), where the simple conversion (field.rs:3407-3415) and the complex staged body run for both callers. The four inputs in `RUNTIME_INPUTS.json` are the exact canonical-scratch `273-toc-*.docx` files the public carrier consumed.
- **Source identity of the reference producer.** Verified as in N6. Today the binary corresponds exactly to the current pre-repair F-X289 tree.
- **Revision 3 changes.** No new contradiction with A1 to A14, the hash expectation, the HLD placement (04 and 12), the riders or the worker acknowledgment.
- **A17's new wording.** No conflict with A15 or A18. A17 overlaps A15's repeat-stability clause, but it isolates the 13085-inserted root and is harmless.
