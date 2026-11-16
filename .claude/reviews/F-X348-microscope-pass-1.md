# F-X348, microscope, pass 1

**Reviewed**: frozen working diff in `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x348-codex`, branch `work/f-x348-codex`, Base `635ecaa1ce376a19e2da54696d9eb37aa7e9533c`. Three tracked files, 1219 insertions and 18 deletions. Full four added test bodies, the private helper, both changed callers, unchanged getter/span editors, affected identity/reference consumer paths and HLD intent were inspected read-only.
**Verdict**: 1 defect, 0 smells, 0 nitpicks.

This independent reviewer authored none of the F348 product implementation,
tests or controller. F376 drafting was paused. Root granted only this canonical
review-file write after the canonical plan writer returned ownership. No
source, tests, HLD, evidence, status or other review file was changed. No
runtime, script import, test, Cargo, formatter, policy command, target access,
cleanup or remediation was performed.

## Defects

### D1, Shared companions do not qualify the promised copied note and comment paths

`crates/rdocx/src/field.rs:26143`
`crates/rdocx/src/field.rs:25822`
`.claude/plans/F-X348-design.md:53`

The approved consumer map requires actual copied note/comment owner
relationships and the shared-versus-copied policy. The new public test creates
notes and comments in the source package, but `rich_data` supplies only
`MailMergeValue::Text`. Its two-record rich-section schedules therefore retain
the existing shared companions rather than importing new note/comment copies.
Actual fixed evidence confirms two body bookmark copies but only one note and
one comment relationship owner in
`.claude/scratch/F-X348-implementation1/green-run1/case-4.log:6780` and
`:7194`, relative to the reviewed worker. The Base3 logs show the same shared
counts. These are valid shared-companion controls, not copied-companion
qualification.

There are separate real affected copy paths. Copied comments first apply their
own relationship map, then `identity_remap`, at
`crates/rdocx/src/field.rs:6849`. Copied notes apply their destination-part
relationship map at `:7004` and pass `identity_remap` through
`remap_fragment_companion` at `:7024`. The current helper is reached statically
from both paths, but the new executed public fixture does not prove those
paths preserve a relationship hyperlink while renaming the same-spelled local
reference. A shared note that never receives a bookmark-name remap would also
survive the original defect, so its success cannot discriminate this case.

Before local acceptance, qualify a bounded existing public rich-fragment copy
schedule that actually reaches both copied companion paths. Assert the renamed
local bookmark/reference, unchanged qualified relationship anchor, each copied
owner's actual relationship target/type/mode, retained payload and save/reopen
result. Keep the current shared-companion schedule as its distinct control.
Reuse an existing test carrier and actual current admission/refusal policy.
Record old-source and fixed-source outcomes for the added discriminator, rather
than calling shared owners copied or silently deferring this local consumer-map
promise to the final binding run. This finding concerns regression/contract
coverage. It is not evidence that the inspected product helper itself is wrong.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Source assessment

The reviewed product source SHA-256 is
`eb954a5abda593c82380b21048e1b6a0c10654f3e7c11fbc64edd6db47f12161`.
HLD04 is `0f55ad64aa2c1dfd7ec804af359bd913d9534c0287098d2e6f8e94d0b01a3757`
and HLD10 is `20a75420c03a2c49bd0b473e629edc199a021aa6d9f24a1b33f5916fbb6d5356`.
HLD14 already contains the aligned approved intent and remains unchanged.

`local_hyperlink_anchor` at `field.rs:15657` first calls the original generic
Word-anchor getter and propagates its original Result. An absent anchor returns
immediately. The secondary scan disables duplicate checks, reads only qualified
attribute keys and does not decode the relationship-id value. A later syntax
error stops that scan and retains the original anchor result. Qualified id
presence, including an empty or entity-spelled value, suppresses local-reference
collection and rewriting without consulting relationship existence, type,
mode or target. Namespace alias, foreign-rebound prefix and unqualified-id
behavior follows the existing resolver.

The collector at `field.rs:15408` and patcher at `:16214` both use that semantic
owner. The patcher retains the decoded map lookup, original attribute key and
existing byte-span edit with `escape=false`. The unchanged identity editor at
`:16162` and raw value editor at `:16272` have the same local replacement bytes
and missing-span error. No whole-element writer or generic-getter alteration
was introduced. Both Start and Empty scanner events reach the selected calls
at `:15269`, `:15290`, `:15780` and `:15812`.

Affected paths examined include template name allocation and reference
collection, copied header/footer patching, rich/flat body identity remapping,
fragment import and its note/comment companion maps, source-backed and ordinary
companion patching, direct fragment freshening, bookmark-id-only publishers,
TOC bookmark-name repair and REF annotation/note drawing-id patching. The latter
id-only maps retain their existing absence of bookmark-name edits. Reference
instruction parsing and local HYPERLINK instruction selection remain unchanged.
No new API, module, graph validator, quota, Source credit or Field allowance is
introduced. F331's approved local-name contract and final assertion vectors
remain constraints.

No additional correctness, panic, namespace, lexical-edit, error-order,
structure or HLD-intent defect was found in this bounded product diff. D1 is
the sole identified test/contract defect. This does not qualify unexecuted
consumers or unrelated grammar and schema rules.

## Recorded execution assessment

The reviewer consumed actual retained evidence without rerunning it:

- Base2 direct case1 has five intended qualified-id inventory mismatches with the local/foreign controls matching. Case2 reports three forced-map lexical mismatches and then the direct-freshen two-reference-versus-one failure. Case3 preserves all eight original getter/error controls. These actual logs are under the worker's `.claude/scratch/F-X348-implementation1/base-run2/`.
- Base2 public template legs fail before semantic assertions with source-normalization owner-correspondence errors. Its wrong-type target expectation also fails a graph premise. Those failures remain historical failures, not template semantic RED or evidence that a specific old owner tuple changed.
- Base3 `base-run3/case-4.log` qualifies all 20 public legs. Nine schedules produce 27 intended relationship-anchor mismatches, with qualified ids, local controls and independently collected graph/owner checks reached. The three two-copy template routes fail on main/header/footer anchors. Sections-rich, flat, internal, wrong-type, missing and unresolved schedules fail on later body/cell/textbox anchors. The remaining legs reach their own controls.
- Actual malformed-graph controls distinguish missing edges and unresolved internal targets from valid resolved graphs. The anchor-free controls use the unchanged generic getter and retain the same malformed per-owner graph. Ordinary old-save IMAGE retargeting is disclosed separately, not relabeled an anchor failure or adopted as new correct graph behavior.
- Fixed GREEN1 logs show four selected functions passing, each one test with 1308 filtered out, and all 20 public legs reaching checks with no mismatches. The inventory, forced-map and original error rows are visible in the raw logs. The executable is `794d2f3f0e7688ab6330c8c54bb7e838ff1b68aee674602e2209561f58c69210`, reported fresh=false at opt1/debug2 with debug assertions and overflow checks enabled.

Root independently authenticated the runtime packet in canonical
`.claude/scratch/S96.1-restart-20261116-1/ROOT-F348-GREEN1-RUNTIME-AUTHENTICATION.json`:
7424 checks, 6470580074 bytes, zero mismatches, actual session1337 exit0,
eight inner clean waits and one outer clean wait. This reviewer read that
authentication and the relevant raw semantic logs, source, fixtures and
results. The bulk archive authentication is attributed to Root, not invented
as an additional reviewer execution. No target or retained executable was
opened or run by this reviewer.

## Limits and remaining gates

D1 blocks a clean microscope verdict. It does not invalidate the genuine
bounded Base2/Base3 REDs or the four actual fixed GREEN functions for their
observed cases. It requires additional copied-companion discrimination.

Meaningful compiled mutants and earned scoped verification remain pending.
Proposed mutation descriptions are not kills. M5's graph/type/mode mutation is
explicitly unsupported by the approved graph-free helper signature, and cannot
be replaced by a lexical proxy or a new graph API solely to claim a kill.
Source restoration and actual positive-control evidence remain required for
the supported mutants.

The unchanged full F331126-row and F32970-row functions, installed Python
same-input coverage, hash49, seven sample outputs, Source/Field accounting,
schema/application qualification, full integrated verification, hosted CI,
SemVer/version work and final sprint gates remain separate pending obligations.
No baseline re-recording, new oracle/native-navigation result, feature
completion, prepare or integration approval follows this review.

Review ends with this report. Ownership returns to INT. Any remediation must
occur in a separately authorized implementation phase, followed by an
independent next microscope pass.
