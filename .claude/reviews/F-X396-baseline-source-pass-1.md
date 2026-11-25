# F-X396, Baseline source review, pass 1

**Reviewer**: Codex INT, independent of the test author.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. No compiler or runtime result is established.

## Scope and identity

Read HANDOVER first and authenticated all seven ordinary members of active F396 F-X396-baseline-source1-20261125, manifest4e277ba3230826cac469d5e29009db87280ac242fc9ae888fdb49b9ebb8ba045. Read the complete233-line tests-only insertion and its before/fixed source identity. The source claims production46f3 remains unchanged, with three new existing-module bodies. Actual byte/path/format/destination/fallback/typed-Field premises remain uncompiled and must qualify before semantic RED credit.

The cases retain actual Native import APIs, the existing surrogate error, exact U+00AD expectations and checked normal Simple Field save/reopen before same-operation RTF export/import. Conditional evidence export is explicitly not an assertion that an artifact exists. No old executable, source helper, target or retired path was accessed by this reviewer.

## D1, new path test assumes a macOS directory on every supported host

Frozen fixed-rtf.rs:4547 hardcodes /private/tmp for its Native path-reader fixture. Linux hosted CI and other supported hosts do not promise that directory. A portable reader regression would fail in fixture setup before the parser behavior it is supposed to qualify.

Use std::env::temp_dir and the same uniquely owned rdocx-s961-f396 filename. Preserve the actual write/open_rtf/remove_file sequence and assertions. Single owned file removal remains explicit even if open_rtf returns an Err. No new dependency, recursive cleanup, product change or weakened path/byte equivalence is needed. Actual current-host execution remains due after this source-only correction.

## Smells

None found.

## Nitpicks

None found.

The review is ended and returns control for the smallest normal fixture correction and affected review before baseline compilation. All A1-A5, meaningful mutants, scoped/microscope and final gates remain pending.
