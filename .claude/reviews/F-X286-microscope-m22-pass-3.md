# F-X286, microscope, overlay m22, pass 3

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

**Reviewer**: Codex, independent agent `/root/contract_337`, on 2026-11-14. The reviewer did not implement m22. This pass reviews the two m21 pass 2 nitpick repairs and their focused evidence, not final F-X286 qualification.

**Reviewed**: custody controller revision 10.2, the added historical patch-pair metadata, the atomic negative-control wrapper and the identity controls. The ordinary worker is still `56a40621`, and the private product patch is still m21 SHA-256 `ab1c4906de9070259cb7ad38a09a31536b5bb404455ccead1e0b5b1e0607c8f2`. All thirteen owner hashes equal the reviewer's independently executed controller 587 record. There is no product-source, semantic-assertion or Rust-profile change.

`C/` means `~/rdocx-temp-custody-20261112/s961-f286-rebuild-1/`. `R/` means `/private/tmp/s961-f286-m22-review3/`.

## Identity and scope

Read the canonical m21 pass 2 report, custody `M22-PROGRESS.md`, `M22-RESULTS.md`, `m22/SHA256.json`, the two new helper scripts and their artifacts, the controller diff against 10.1, the base metadata and recorded runs 588 to 590. Every identity in `m22/SHA256.json` matches the actual file before and after this review.

| Item | Authenticated SHA-256 prefix |
|---|---|
| Controller 10.2 | `acdc5c20` |
| Retained controller 10.1 | `7863b18d` |
| Current base metadata | `58276fc7` |
| Retained BASE.m21 | `36351219` |
| N1 helper | `d7c16e87` |
| N2 helper | `3f420a3a` |
| Controller 590 result | `b24de7c5` |

The controller diff adds only the historical-pair identity gate, its output proof field and the corresponding revision text/import. Every semantic child remains unchanged. The earlier controller and metadata are preserved. Recorded logs 582, 587, 588, 589 and 590 still match their ledger hashes, including the original traceback-only evidence.

## N1, closed

`C/m22/negative-control.py:11` to `:22` now separates the failing generator child from the wrapper's output-state assertions. Run 588 records child exit 1, the actual `FileNotFoundError` for the deliberately missing original subject, final output absence and the exact two partial filenames. Its artifact also pins both payload hashes. Wrapper exit 0 means those negative-control assertions passed, not that the generator succeeded.

The reviewer independently reran the helper with only scratch and output destinations changed to its own prefixes. No custody input or old log was modified. Actual observations:

| Observation | Independent result |
|---|---|
| Generator child | Exit 1, missing `SUBJECT.original.docx` in the deliberately incomplete provenance copy |
| Final output | Absent |
| Partial output | Present, exactly `REPLACEMENT.xml` and `SUBJECT.docx` |
| Partial payload hashes | `48f42399` and `4f06e5be`, matching the pinned supplement |
| Wrapper | Exit 0 after all assertions |

Evidence is `R/negative-control.log`, `negative-control.exit` and `negative-output-observation.json`. The copied helper is retained in `R/negative-control.py`. The generator uses its pinned Homebrew Python 3.14 interpreter, as the original supplement protocol requires. The wrapper uses the exact uv Python 3.12.13 interpreter from custody.

This repairs the evidence omission identified at `C/logs/run-582.log:1` by adding an attributed successor observation. The old failed run is preserved without rewriting its contents.

## N2, closed

`C/scripts/f286_controller.py:535` to `:561` requires exactly the m19 and m20 historical pairs. It verifies both original and minimal artifact hashes, applies each encoding to the same thirteen owner files from the pair's named base commit, and compares all resulting owner hashes before accepting the current overlay identity. The resulting proofs are recorded in `minimal_patch_proofs`. A hash match alone cannot satisfy the new gate.

The current base metadata pins the four actual historical artifacts. The retained BASE.m21 still describes its historical state. The current controller consumes the new mandatory fields, so the two minimal encodings are no longer unverified milestone-table claims.

The reviewer independently executed the positive identity check and all four controls from copies with only scratch/artifact destinations changed. Results:

| Control | Independent result |
|---|---|
| Positive current identity | 4942 tracked files authenticated, both historical pairs proved equal across all thirteen owners |
| Corrupted original bytes | Refused with `m19 original patch hash mismatch` |
| Corrupted minimal bytes | Refused with `m19 minimal patch hash mismatch` |
| Missing pair | Refused with `minimal patch pair set differs` |
| Hash-consistent unequal encoding | Refused with `m19 minimal patch owners differ` |

The unequal control substitutes the genuine m21 patch and its correct hash as the m19 minimal alternative. It therefore distinguishes applied owner equivalence from checking only declared hashes. All four controls use copied metadata and payloads. They do not mutate any real pinned artifact.

Evidence is `R/identity-controls.log`, `identity-controls.exit` and `identity-controls.json`, with the exact scratch helper in `R/identity-controls.py`. Both independent helper wrappers exited 0 after their expected child/control outcomes. `R/REVIEW-IDENTITY.json` records the local evidence hashes.

## Recorded controller successor

Run 590 is INT-executed evidence inspected by this reviewer, not a claimed second reviewer execution. Its recorder child exits 0. Its actual result has 72 outcomes, comprising 48 pass, 18 pass with exact expected caught panics and six successful builds. All 143 RED receipts have one selector and match their table. `complete` is true and `failures` is empty.

The new historical-patch proofs precede the unchanged semantic children. Every owner/input guard holds. Its thirteen owner hashes equal both the reviewer's actual controller 587 and the independent positive identity check in this pass. Runs 588, 589 and 590 have authenticated raw log hashes and separate successful recorder outcomes. No unaffected semantic campaign was rerun solely for this review.

## Defects

None.

## Smells

None.

## Nitpicks

None. Both retained pass 2 nitpicks are closed by the inspected repairs and independent focused observations.

## Checked and not found

- Correctness and contract: N1 records the claimed filesystem state, and N2 makes all four historical pins plus applied thirteen-owner equivalence mandatory. No additional finding.
- Tests: child failure, wrapper success, artifact identity and semantic outcomes are distinguished. The unequal-owner control defeats a hash-only implementation.
- Panics and OOXML: no product code, parser, serializer or Rust assertion changed. No additional finding.
- Structure: no product trait, generic, module or public surface changed.
- Preservation: prior metadata, controller versions, patches and raw logs remain authenticated. No held worktree was accessed.

The independent commands used the exact toolchain/oracle PATH and uv interpreter from custody, with `RUST_MIN_STACK=8388608`. No Cargo build, target reuse, profile change, NativeAll, PythonAll, RSS, timing, Office observation or final full gate was performed in this pass. Final source composition, the original F-X286 campaigns, deferred plan text and HLD disposition remain pending.

This zero-finding review ends here and returns control to the integrator. No confirmation pass is needed.
