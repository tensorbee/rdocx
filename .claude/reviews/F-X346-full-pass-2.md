# F-X346, full microscope, pass 2

**Reviewed** `work/f-x346-codex` working diff at claim `1174707b6`, with the acknowledged canonical plan revision `dfd303e2c`. The diff contains 13 files, 6,452 insertions and 332 deletions. All seven product Rust files match the source of graph `dc12db208d9f68bfc80f009a2eff31e0dd080ca599722ac7124622b1dd1f8691`. The added regression is in the existing test file. Its standalone run uses the same seven test functions and helpers, with formatting differences only.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

## Prior findings

### D1, Closed

`../rdocx-s962-f-x346-codex/crates/rdocx-oxml/src/content_control.rs:2787`
`../rdocx-s962-f-x346-codex/crates/rdocx-oxml/src/content_control.rs:4056`
`../rdocx-s962-f-x346-codex/crates/rdocx-oxml/src/text.rs:22615`
`../rdocx-s962-f-x346-codex/crates/rdocx/tests/regression_test.rs:435417`

The accepted inline capture forwards the existing optional Main form observation through its actual captured map. Generic cursor selection, raw-control fallback and ordinary child parsing retain their established roles. The existing Field grouper owns the physical runs. Reindexing drops the replaced run slots, shifts surviving suffix runs to their projected slots and changes only the first component of nested child paths. The collector reads accepted modeled form names, and the Main copy observer can use only the corresponding published Field lineage. The later reader and writer still check the live field, exact physical range and existing copy reservation. No source authority comes from an equal name alone.

The new inline regression failed on the previous product with `returned Word model path changed` while all six previous tests passed. On the new graph all seven standalone tests passed. I checked the 12 occupied and plain Main and Header archive outcomes against their linked graph. In all occupied cases the inline `MailMerge1` remains in its original `w:sdt` and the final Main `MailMerge2` owns its physical bookmark. Plain controls allocate Main `MailMerge1`. The regression checks an unchanged literal suffix, and I traced the remapping for scalar and nested inline paths by source. A suffix scalar inside a nested inline control did not have a separate archived execution in this review.

### D2, Closed

`/private/tmp/s962-f346-combined-regression.eKZCCUKL/__pycache__/verify-close-cases.cpython-314.pyc`

The flagged cache is absent. The worker has no untracked files, generated samples or new test files. I found no other disposable interpreter cache under the inspected F-X346 temporary roots. The retained inputs, archives, controls and graph records remain qualification evidence.

### D3, Closed

`../rdocx-s962-f-x346-codex/docs/hld/14-development-backlog.md:9741`

The original refusal is historical. The same story describes the current supported routes, physical identity rules and existing regression gate. The architecture, packaging and bindings descriptions agree with the inline reader and copied-form behavior.

## Not found

- Correctness and contract. The accepted inline reader now reserves outside form names, with no changed treatment of absent or empty values, independent form names, or F331 bookmark groups. Repeated output, adjacent raw text-box replay, Table Cell validation and unchanged Note preservation retain their selected owner and existing reservation paths.
- Panics and OOXML. The new slot map uses the established physical cardinality checks, exact source spans and bounds-checked surviving slot lookup. Namespace-qualified owner selection and lexical form metadata remain under the existing parser and publisher. The saved Main and Header controls preserve physical form placement and exact copied bookmark pairing.
- Tests and structure. The worker regression assertions match the standalone RED and GREEN control. Same-graph evidence includes all 152 rebuilt cases, nine supplemental Name cases, 24 related cases, 18 setter operations and strict product Clippy. The formal fresh worker-scoped invocation, remaining named local gates and the integrated Native, binding, Word and hash verification were active or due. I did not run Cargo or any test executable during this review.
- Hygiene beyond the closed finding. The working diff passes `git diff --check`. No production trace or incidental output writer was added in the remediation. No source, tracker, scratch or evidence file was changed during review.
