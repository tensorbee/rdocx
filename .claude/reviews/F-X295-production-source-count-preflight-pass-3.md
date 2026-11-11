# F-X295, R4-only retention review, pass 3

**Reviewed**: Readiness-authored frozen successor3, two-file CI/policy delta only. Prior pass2's source closure of R1/R2/R3 and unchanged full implementation assessment are inherited without repetition.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in this affected scope. D295-R4 is source-closed. No compiler, import, policy test, product runtime, collection or hosted action was executed.

## D295-R4 source-closed

`.github/workflows/ci.yml:410` adds one pinned upload-artifact step immediately after the existing single workspace child, with `if: always()`. Its paths at418 through421 retain the actual workspace stdout, stderr and JSON journals/outcomes, plus preceding Native collection JSON source/artifact metadata. These match the recorder's actual output directory/file suffixes. The route covers success and failure. Existing14-day retention is reused, missing files warn rather than fabricating an execution result, and no continue-on-error masks an upload or earlier workspace failure. Large retained executables are not selected.

The ordinary suite command and one-execution schedule are unchanged from successor2. This retention source neither adds another workspace execution nor creates a hosted LOCAL prefix prerequisite. Unrelated sample, font and golden retention remains unchanged.

`scripts/test_sprint_workflow.py:11143` checks the same actual Test-job retention step, pinned action, always condition, retention policy, all three workspace suffixes and earlier collection JSON. At11200 the existing finite mutation method changes that actual parsed step, rejecting deletion, failure-only selection and missing stdout/stderr/JSON patterns through the same policy assertion. These are source-prepared controls, not observed mutation outcomes. No new false runtime or hosted result is claimed.

## Exact authentication

- MANIFEST6862d97875233c5344c558756a5a6c40258f0db193a530d1c2e58b9b3c4ba605 authenticates all34 members. HANDOFF44bb1d902d8f3528a88f475974d6852f941f0c2149c561d92449b77678211927 is exact.
- Full4626 mapf78fa29336a8aff358d882be3637d71625a2e2beffa2a71b3758420a5b8104b8 matches every current worker file and exact tracked membership. Compared to successor2, only .github/workflows/ci.yml and scripts/test_sprint_workflow.py change. All other4624, including every Rust source, are byte-identical. Both retained before files match successor2.
- R4_ONLY.patch445b4050a60e91a4c23d81c5cd331907a3351c43b5d929254e2840bdc214be1c is the complete affected delta.
- INPUTSf82e48c4b09b54a56ffb5184b561acfbe2d25aff5c98a2db637f9e62d4b4ce05 changes only admission kind/current source/external pins. All tool/external hashes authenticate. run-local.py, run-python-role.py and the old Word collection-reference applicability are byte-exact successor2. Fresh local-1 output is absent. Source/producer results from previous cohorts are not relabelled as current.

## Other categories and boundary

Zero additional defects in retention path/condition/failure custody or the introduced policy mutations. Zero smells. Zero nitpicks. The prior findings and failed receipts remain unchanged. No source or state was edited during review.

Current affected checks, actual31 LOCAL outcomes,500+2 collection, original issue custody, policy mutations, scoped verification and integrated provider ancestry remain unperformed prerequisites to their respective claims. Full original functional/numerical/native/public/schema/typing/package/WASM/hash/pixel/F286/memory/consolidated-timing gates remain pending. This clean affected source review is not provider completion, actual CI evidence or final feature qualification.

Review pass ends with this file.
