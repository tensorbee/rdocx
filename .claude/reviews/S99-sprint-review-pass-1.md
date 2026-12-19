# S99 sprint review, pass 1

**Reviewed**: `sprint/s99` at `af2000f44` against main merge base `494fa74030e5b99b60e78b9ce931c3e3e1022b50`. The delta covers 98 files with 19,722 insertions and 1,504 deletions. Crates touched are `oxml-core`, `oxml-opc`, `rdocx`, `rdocx-cli`, `rdocx-layout`, `rdocx-oxml` and `rdocx-py`.
**Implementer**: Codex sprint coordinator and feature workers, with the user's separately completed F-292 implementation checkpoint.
**Reviewer**: Codex, independent reviewer requested by the S99 run state.
**Verdict**: 0 blocking, 2 should-fix, 0 nice-to-have.

## Blocking

None.

## Should-fix

### S1, clarify the Word comparison boundary in the sprint and backlog gates

`docs/sprints/CURRENT_SPRINT.md:46`, `docs/hld/14-development-backlog.md:3210`

The broad wording implies parity even for independent comment definitions. The approved F-295 design already records Word retaining both comment definitions on native Accept All and Reject All. It qualifies native revision parity where a native revision is representable and separately requires rdocx to recover each source graph. The final mixed library-generated witness confirms Word retained the edited thread while rdocx recovered the original thread. Related-story text, normalized run splits, controls and fields otherwise agreed in the sampled directions. Clarify the summary and backlog so the native comparison and rdocx comment graph obligations read consistently with the approved design. The F-292-only waiver is unrelated. `.claude/plans/F-295-design.md:19`, `.claude/plans/F-295-design.md:34`, `.claude/plans/F-295-design.md:62`, `.claude/scratch/S99-comparison-witnesses/native-word-audit.txt:8`, `docs/sprints/AS_BUILT.md:24614`.

### S2, retire the stale Native copy refusal in the architecture overview

`docs/hld/03-architecture.md:3872`

This summary still says Native insertion and append intentionally refuse selected `commentsIds` and `commentsExtensible`. F-293 admits qualified selected modern rows, related metadata and compatible people joins in the three Native methods. The earlier updated section and F-293 backlog state that boundary, with unsupported ownership and opaque root rejection preserved. Align the overview to those sections. `docs/hld/03-architecture.md:3095`, `docs/hld/03-architecture.md:3111`, `docs/hld/14-development-backlog.md:3194`, `.claude/scratch/S99-repaired-workspace-tests.log:5876`.

## Nice-to-have

None.

## Milestone gate

The M24 end gate requires an approved capability matrix without unexplained partial rows plus broad authored documents and pinned corpus evidence across validation, mutation, reopen, rendering, accessibility, preservation and binding parity without Word repair. S99 is one collaboration sprint within M24. Its scoped evidence supports the six recorded deliveries. M24 end-of-milestone qualification remains outside this review. `docs/hld/14-development-backlog.md:2654`, `docs/sprints/CURRENT_SPRINT.md:18`.

- F-291's ordinary named cases exercised both resolved views, owned placement and malformed or stale handles. Native controls matched scalar, fixed-width and full-grid cases in both directions. The wider native control's auto-fit and nested grid normalization is recorded. F-292's committed local provider and named ordinary cases were accepted under the user's waiver of only the final Word resolution and SDK validation checks. `.claude/plans/F-291-design.md:103`, `.claude/scratch/S99-repaired-workspace-tests.log:5880`, `.claude/scratch/S99-repaired-workspace-tests.log:6031`, `docs/sprints/AS_BUILT.md:24574`, `docs/sprints/AS_BUILT.md:24584`.
- F-293 local checks covered imported anchors in the excluded owners, native copy, qualified companion namespaces and terminal paragraph or picture edits. Native Word outputs retained the anchors, durable IDs, reply parent and picture bytes. Word's changes to the recorded author and date tuples and synthetic people records remain explicit. F-294's ordinary editing-range and forms controls have named local passes and pinned Word observations for their respective user-visible policies. `.claude/scratch/S99-repaired-workspace-tests.log:5863`, `.claude/scratch/S99-comment-witnesses/native-word-audit.txt:1`, `.claude/plans/F-294-design.md:34`, `.claude/scratch/S99-repaired-workspace-tests.log:5877`.
- F-295 exercises mixed graph recovery, options affecting source authority and both table property views. The retained Word audit has zero differences for both row and cell resolutions and for related-story acceptance after text-run normalization. Related-story rejection has the recorded comments exception in S1. Reporter originals remain in S113. F-296 has named ordinary publisher, deterministic field and imported-core controls, and the two retained installed-binding DOCX outputs compare byte for byte. Signing-specific A296-3 remains excluded. `.claude/scratch/S99-repaired-workspace-tests.log:5863`, `.claude/scratch/S99-comparison-witnesses/native-word-audit.txt:5`, `.claude/plans/F-295-design.md:51`, `docs/sprints/AS_BUILT.md:24624`.
- I counted 9,748 passing Rust cases and 90 ignored across 57 result lines, with zero failures. Installed Python recorded 1,629 ordinary cases and 95 rendering cases plus one separately passing timing case. The identified release-style wheel passes the eight stub modules with local symbol stripping disabled after the stripped build failed to load. Strict typing evidence is separately retained. The scoped full run excluded the named security-related cases and the supply-chain vulnerability scan. `.claude/scratch/S99-repaired-workspace-tests.log:1`, `.claude/scratch/S99-python/ordinary-suite.log:43`, `.claude/scratch/S99-python/rendering-suite.log:13`, `.claude/scratch/S99-python/rendering-timing.log:2`, `.claude/scratch/S99-python/release-stubtest.log:1`, `docs/sprints/AS_BUILT.md:24633`.
- The hash harness matches 49 entries and the pinned Poppler pixel comparison matches seven buffers. Cargo's dry run verified 22 archives. The wrapper's first archive-location assertion looked in an empty directory. Readback found all 22 artifacts in `target/package`, the largest at 9,725,230 bytes. Among all 22 archives compared to the clean dry-run copies, the only payload differences were the two README members. Both match the tracked `97c50203` blobs, and the following README gate passed examples and inventory checks. `.claude/scratch/S99-repaired-hash.log:53`, `.claude/scratch/S99-repaired-pixels.log:54`, `.claude/scratch/S99-repaired-package-network.log:1314`, `.claude/scratch/S99-repaired-readme-measurements.log:223`, `docs/sprints/AS_BUILT.md:24639`.

## Not found

No blocking interaction findings in ordinary revision, comments, comparison or annotation lifecycles. No blocking duplication, layer dependency, undeclared dependency, unrequested public surface, harness delta, or scope evidence findings. The sprint changes no Cargo manifests or lockfile. The latest verification record is at the pre-ledger source and the subsequent ledger commit requires the canonical metadata adoption. No earlier gate was re-executed during review. `.claude/scratch/S99-run.json:121`, `.claude/commands/sprint-review.md:30`.
