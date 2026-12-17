# F-X243, all aspects, pass 1

**Reviewed**: `work/f-x243-codex` working diff at Base `027453971`, seven tracked files, 1829 insertions and 56 deletions. The independently checked binary diff SHA-256 matches the frozen receipt `117aea18823f5d290a0cc2246677288e7ab0861f5139e8031efa220864361240`.
**Verdict**: 3 defects, 0 smells, 0 nitpicks.

## Defects

### D1, value suppression loses the widget's position in tagged reading order

`crates/oxml-pdf/src/writer.rs:1085`, `crates/oxml-pdf/src/writer.rs:1114`, `crates/oxml-pdf/src/structure.rs:272`, `crates/oxml-pdf/src/structure.rs:435`, `.claude/plans/F-X243-design.md:39`

A marked paragraph can own three adjacent leaves, with its middle leaf named as the widget value. Filtering removes that leaf and leaves the two static neighbors inside one marked-content wrapper. The marked-content walk records one MCR at the first neighbor and stores the Form at the removed leaf's order. The structure writer therefore emits the MCR for both neighbors followed by the Form child. The resulting reading sequence puts the field after the trailing neighbor. Give A243-4 a marked paragraph with separately identifiable before and after text and an attributed middle value. Verify a reachable ordered before MCR, Form OBJR and after MCR with coherent page stream IDs and parent-tree entries. The current tagged test only covers geometry-anchored widgets without value leaf indices. `crates/oxml-pdf/src/writer.rs:3811`.

### D2, finite endpoints can still produce a non-finite appearance box

`crates/oxml-pdf/src/writer.rs:695`, `crates/oxml-pdf/src/writer.rs:1194`, `.claude/plans/F-X243-design.md:36`

The preflight verifies each narrowed endpoint and compares their ordering. The appearance writer later subtracts those endpoints as f32. With a normal page and a checkbox at x = -3e38 with width = 6e38 and ordinary positive height, left and right are finite and distinct, but their f32 difference is infinite. The checkbox bypasses text shaping and reaches the appearance writer with a non-finite bounding-box width. Validate the derived appearance extents in the same precision as their consumers before allocating output. Add this finite-input overflow case alongside the existing NaN case and require field-specific refusal with no PDF bytes. `crates/oxml-pdf/src/writer.rs:727`, `crates/oxml-pdf/src/writer.rs:3584`.

### D3, blank tooltips use inconsistent fallback across the two tagged publishers

`crates/oxml-pdf/src/writer.rs:929`, `crates/oxml-pdf/src/writer.rs:962`, `.claude/plans/F-X243-design.md:39`

Tag preparation treats a blank or whitespace-only tooltip as unusable and emits the stable field name as Form Alt. Field serialization emits TU for any Some value, including blank strings. This leaves a blank authored-tooltip entry in precisely the fallback case where the approved rule requires TU to be absent. Use the same prepared usable tooltip in both publishers. Exercise Some whitespace beside a nonblank tooltip and None, retaining the correct fallback and object references. The current tagged test compares a nonblank value and None. `crates/oxml-pdf/src/writer.rs:3846`.

## Smells

None.

## Nitpicks

None.

## Evidence and pending checks

- A243-1 checks two page heights, independent page and parent backreferences, text, button and choice flags, link survival, split refusal with one-based pages and the malformed geometry and invalid leaf cases tested so far. `crates/oxml-pdf/src/writer.rs:3502`, `crates/oxml-pdf/src/writer.rs:3579`.
- A243-2 and A243-3 check explicit appearance state and streams, absent versus explicitly empty choice values, a passive percent-encoded date entry, omission on unset date, removal of attributed page paint, independent text and glyph encodings, complete embedded font bytes, CID-to-glyph and width for an initially unpainted character, and visual Hebrew placement while the field value keeps logical UTF-16 order. The recorded intermediate Hebrew RED and final GREEN are distinct from viewer editing evidence. `crates/oxml-pdf/src/writer.rs:3667`, `crates/oxml-pdf/src/writer.rs:3722`, `crates/oxml-pdf/src/writer.rs:3748`, `.claude/scratch/F-X243-progress.md:21`.
- A243-4's tagged test observes widget ParentTree keys, tagged Form and OBJR references, reachable structure parent, correct page and Tabs S, plus the covered tooltip modes. This does not discriminate the combined paint and tag order or whitespace fallback defects above. A243-5's empty slice delegates to the ordinary or requested archival path, and local byte comparisons and the named ordinary byte pin passed. `crates/oxml-pdf/src/writer.rs:3873`, `crates/oxml-pdf/src/writer.rs:3910`, `crates/oxml-pdf/src/lib.rs:104`, `.claude/scratch/F-X243-progress.md:29`.
- The worker's scoped three-case result, strict Clippy and current diff identity apply to the frozen implementation. Pending final pypdf, veraPDF, native viewer Unicode editing and save/reopen, PDF/A and PDF/UA, integrated deterministic hash and pixel, WASM and packaging evidence have no acceptance credit here. No external oracle or additional build was run during this review. `.claude/scratch/F-X243-progress.md:3`, `.claude/scratch/F-X243-progress.md:35`, `.claude/scratch/F-X243-progress.md:39`.

## Not found

No additional panic, structure, OOXML or hygiene findings. The reviewed source adds PDF writers and leaves the parser unchanged. The scoped Cargo target and retained oracle setup are active sprint evidence. No unrelated untracked files appeared in the worker.
