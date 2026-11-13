# F-X300, composition, pass 1

**Reviewed**: no-ff merge 71499d3c of behaviour commit fff3c541 with canonical
sprint head 5120d47c. The merge base is the claim Base 6a05cd80. F-X287 at
e2618518 is deliberately absent. The worker tree is clean at 71499d3c.

All three frozen records match `git` byte for byte:

| Record | sha256 | Matches |
|---|---|---|
| `FINAL-behaviour-vs-Base-6a05cd80.diff` | 8c06c003 | `git diff 6a05cd80 fff3c541` |
| `FINAL-composed-vs-canonical-5120d47c.diff` | 2e75d3fb | `git diff 5120d47c 71499d3c` |
| `COMPOSITION.diff` | 18d77446 | The combined merge diff. The resolution was read with `git show --remerge-diff 71499d3c` |

**Verdict**: 0 defects, 0 smells, 1 nitpick

## Behaviour commit

fff3c541 has parent eabd8b67. Its code blobs equal the frozen source of
microscope pass 3: font.rs aecd6619, line.rs 8888fda6, engine.rs a0633071 and
document.rs 56be64c0. HLD 03, 08 and 15 are unchanged. HLD 12 differs from the
pass 3 frozen diff (`pass3pre-FINAL-full-vs-Base-6a05cd80.diff`, sha256
632513de) only by reflowing the 84-character line, which was a pass 3
nitpick. The three committed review files are byte identical to the custody
reviews (9319986b, fa382ec1, 7685e37c).

## Resolution

The remerge diff shows exactly three hand edits relative to Git's automatic
merge.

1. **The paragraph lookup predicate** (`crates/rdocx-layout/src/engine.rs:6887`
   to 6915 in 71499d3c). F-X300's `candidate_matches` closure, budget gate,
   probe and windowed route are kept. Only the withdrawn
   `entry.key.allow_body_distribution == allow_body_distribution` line is
   removed. Full model equality still comes first, followed by width,
   revision view, revision style, grid and singleton script in their old
   order, ending at engine.rs:6900. The trace stage arithmetic is untouched.
2. **The two L5 fixtures** (engine.rs:18957 and 19381). These are covered in
   the next section.
3. **HLD 08** (`docs/hld/08-rendering-spec.md:1680`) drops "body distribution"
   from the context list.

No other file needed a hand edit. `git grep` finds no remaining
`allow_body_distribution` or "body distribution" in `crates` or `docs/hld` of
71499d3c, except the explanatory test comment.

## The flagged fixture adaptation

Context duplicate 3 used to flip `allow_body_distribution`. It now sets
`content_width_bits ^= 2`, both in the existing leg's subcase 2 and in
P-chain.

**The mechanism is the same rejection.** The duplicate has the same
fingerprint and an equal model, then fails a predicate that follows Eq. That
is the same `equal && !matched` outcome (trace stage 2), produced by the same
`&&` chain after Eq. Bit 1 of the width bits differs from the actual width
and from the target owner's bit 0 flip, so it can never match.

**Every remaining post-Eq predicate is still individually discriminated.**
Plan lines 380 to 390 and amendment 2 section 5 require each context
predicate to follow Eq and never enter the key or move ahead of it. Each
remaining predicate still has an entry that differs only in that predicate:

| Predicate | Entry that differs only there |
|---|---|
| width | the target owner |
| revision view | duplicate 0 |
| revision style | duplicate 1 |
| grid | duplicate 2 |
| singleton script | duplicate 4 |

A mutant that deletes or reorders any remaining predicate is still killed by
its own entry.

**Duplicate 3 adds no unique kill, and that is acceptable.** It is now a
second width case. The only predicate it uniquely covered no longer exists,
so no surviving rule loses coverage. Keeping five duplicates holds n at 71
and leaves every amendment 2 pinned value valid:
- `B(71) = 2,982`
- doc A at 3,051 and 2,940
- doc B at 3,070 and 2,955
- the target rows `(12..16, 2) (17, 3)` and the P-chain tail

Dropping to four duplicates would have changed values the adopted amendment
pins. LOCAL12 run 142 passes all six paragraph legs on the export.
`docs/hld/12-testing-strategy.md` still truthfully says "an equal model with
each later context field changed".

## Behavioural interference

F-X290's withdrawal (41403565) made these changes:
- It removed `ParagraphCacheKey::allow_body_distribution`.
- It removed the `layout_body_paragraph` parameter and the producer-side
  computation in the body loop.
- It removed `WordParagraphPaint::allow_equal_total_body_distribution`.
- It removed the paginator redistribution and its tests.

None of these interferes with F-X300:
- **Paragraph cache.** The key builder and the lookup predicate lost the same
  field. F-X300's index, which stores only the fingerprint and the ordinal,
  its gate, probe and window, and the six publish and stage seams with their
  discards and row-charge enforcement are independent of key content. Entry
  byte formulas are measured from the live values, and every F-X300 headroom
  fixture computes from current bytes, not constants.
- **Restart cache.** Body entries, the identity writer, owner rows, the
  plain domain and the backing reservation depend on `BodyContent` and
  `RestartBodyEntry`, not on paint fields or the removed parameter. Retained
  paint is compared as a whole struct on both sides, so the field removal is
  symmetric.
- **Other canonical code changes.** F-X314 (attribute value escaping) can
  change identity writer bytes, but it does so identically for the retained
  and current sides. That leaves the same-allocation row shortcut equivalent.
  F-X292 and F-X291 do not reach either cache.

## Rerun evidence on the composed tree

The batch (`composition/batch.sh`) exports `git archive 71499d3c` to a fresh
directory with a fresh target. `run.py` now takes `WORKER` from `RUNPY_CWD`,
so runs 141 to 152 hash the export. The export hashes are font aecd6619,
line 8888fda6 and engine fa242136, with `source_changed_during_run` false.
These equal the 71499d3c blobs. The logs compile every crate from the export
path.

| Check | Runs | Result |
|---|---|---|
| LOCAL12 | 141 to 143 | Exactly the twelve names. All 11 legs report ok |
| fmt | 144 | Pass |
| clippy, `-D warnings`, all features | 145 | Pass |
| `oxml-layout` no-default | 146 | 160 |
| `oxml-layout` suite | 147 | 162 |
| `rdocx-layout` suite | 148 | 438 passed, 0 failed, 1 ignored |

**Harness and goldens are genuine.**
- Run 150 regenerated every sample in the export and reported
  `hash_harness: 49 entries match`.
- Run 151 reported `golden_png_harness: rasterizer pdftoppm version 26.01.0`
  and `7 page-one pixel buffers match at 150 DPI`.
- `scripts/hash_baseline.json` and all of `scripts/` are unchanged from
  6a05cd80 to 71499d3c, so no baseline was re-recorded to obtain the match.
- Base had 20 deltas against this same baseline. Their disappearance fits
  F-X290's withdrawal restoring pre-F-X290 output, and it shows F-X300 adds
  no output delta to the composed tree.

**The remaining failures are exactly as claimed.**
- Run 152, in output order:
  - `rdocx` lib: 1208 passed, 1 failed.
  - `integration_test`: 582 passed, 5 failed.
  - `regression_test`: 2531 passed, 0 failed.
- The failures are exactly the six names in `composition/remaining-failures.txt`.
- **Five are F-X287's.** They were in Base's pre-existing set with identical
  sites, F-X300 does not touch the comparison code, and canonical 8d2ae2b5
  attributes them to F-X287 remediation integrated at e2618518.
- **One is environmental.** The sixth fails in the export with
  `Command '('git', 'ls-files')' returned non-zero exit status 128`. It passes
  when run alone in the worker at head 71499d3c (run 153).
- The fourteen names in `composition/now-passing.txt` are all members of the
  earlier Base-equal failure set.

## Nitpick

- `/private/tmp/rdocx-s961-f300-claude-3-target` (11G) and `/private/tmp/rdocx-s961-f300-claude-comp-src` (147M), named at `COMPOSITION.md:39` to 40, still exist after the batch. Only target -4 is recorded as deleted. Remove both under the disk-control rule once the evidence is retained.

## Not found

- **Merge correctness:** no conflict marker or lost hunk. The automatic
  merges of `crates/rdocx/src/document.rs` and HLD 03 and 12 compile and
  pass.
- **Composition contract:** the edits are limited to what the F-X290
  withdrawal forces. F-X300's amendment 2 rule, values and HLD texts
  survive.
- **Exclusions:** F-X287's composition is deferred to prepare, as stated. No
  build was needed for this review, and no `/private/tmp/s961-f300-comp1-*`
  directory was created.
