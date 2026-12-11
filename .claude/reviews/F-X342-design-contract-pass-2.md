# F-X342, design contract pass 2

**Reviewer**: independent Codex agent `/root/contract_334`, 2026-11-14.
**Reviewed plan**: canonical revision 3, SHA-256 `9e92aac187c22f6ef8f03b6997d646998660b948f65cd3352bee224c5f7b43cf`.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

This independently reviews the designer's repair of pass 1. It does not change
the plan's draft status, implement the feature, approve its own prototype or
claim final qualification. The reviewer did not author the repair. The only
canonical write is this report under the INT's explicit writer handoff.
The separate F331 implementation remained frozen throughout this phase.

`C3/` means `~/rdocx-temp-custody-20261112/s961-f342-design-1/codex-r3/`.
Its HANDOVER was read first. `R/` means `/private/tmp/s961-f342-contract-c2/`.
Original revision 1/2 evidence and pass 1 remain attributed and unchanged.

## Findings closure

| Finding | Independent assessment |
|---|---|
| D1, retained producer attributes become malformed | Closed for the proposed repair. Plan `:86` specifies surgical deletion. `C3/clean-proto/text.rs:30773` validates the root and target declaration, locates its lexical value and removes only the key/equals/delimiters and one preceding separator. It no longer reconstructs unrelated attributes. The same public oxml and Native witnesses that failed in pass 1 now retain legal single-quoted values containing literal double quotes, valid attributes and successful reparses/saves |
| D2, retained border route bypasses helper | Closed. `C3/clean-proto/paragraph_properties.rs:2364` applies the helper after the existing border merge and before transport accounting. Plan `:86` lists all four retained-child publication routes. The original border witness now loses its redundant Word declaration. The expanded sixteen controls cover ordinary/scoped edits, both edit orders, edited and retained selected borders, duplicate carriers, producer payload and required foreign bindings |
| N1, F334 provider status | Closed at plan `:116`: F334 is an approved revision 4 provider contract, while actual integrated readiness remains pending. The old F334-free TOC observations remain explicitly historical |

No new outside defect, smell or nitpick was found. F354/F355 keep their separate
registered scope. The adopted Q1/Q2/Q3/Q4/Q5 decisions are preserved.

## Independent source and artifact authentication

Clean product hashes are:

- `text.rs`: `2ca14aeb3f0da9a75338ca3ea9a6b13ef242dd0c96d92a027a86c3b9dcba0f62`.
- `paragraph_properties.rs`: `64f21c68769376bb48d31692ebd3312281e1bdc8bede2921d3caf6b7f7a10529`.

The actual test-source text hash is `5b9bf1f7`, containing the appended
test-only guard carrier. Removing that appended carrier reproduces the clean
product text, apart from trailing whitespace. No additional shipping source
change is hidden by that distinction.

I independently rehashed all 359 frozen inputs against the retained actual
prototype export and `C3/PREFLIGHT.json`. Every input matches. The manifest
hash is `f642c00e08a288eb45b8fef3a17bce2a40ad8251a98cde5cd910cf94d696e138`.
Each new broad log and its identified currently retained artifact was rehashed,
and named outcomes were parsed rather than inferred from summaries.
`R/AUTHENTICATED.json` records these checks.

The unchanged declared Base evidence remains applicable as authenticated in
pass 1. Revised-source results are distinct actual executions. Commands retain
explicit manifest/cwd and the same exclusive prototype target association,
toolchain 1.97.1, locked/offline/jobs 2, stack 8388608 and TEST/DEV opt-level 1.
No timing, RSS, native application or future claim-Base qualification follows.

## Actual revised-source evidence

| Observation | Authenticated result |
|---|---|
| Native whole lib | Actual child 0, 1218 passed and 13 ignored. All 1231 named outcomes and ignore reasons equal revision 2. Artifact `c1e8c84327c5b8c725f338a38b7daf36d09421e2925b2a937fe29e20ff891197` |
| Whole regression | Actual child 0, 2533 passed and 7 ignored. All 2540 outcomes and ignore reasons equal revision 2. Artifact `d4b93f43d04fc9387845300d79073cb15acd83f8df55b7386ded2caf2cb7de33` |
| Restored whole oxml lib | Actual child 0, 1321 passed. The restored artifact differs from the initial artifact, so the designer actually executed the full fast oxml suite again. Final identified artifact `1e8e8d3166a6cb23ccae714669932ca90c874d0d805a900108d5ee5c315782ba` |
| Original public corpus | Revised stdout is identical to the original 120-leg result. I rehashed both sets of all 1205 parts and 120 packages. All 1325 file hashes agree |
| Original 18 F320 expectation re-pins | Retained exact 2 A10 and 16 A20 changes remain covered by the successful revised Native lib and its unchanged outcomes |
| Original public witnesses | Designer old-bad-prototype RED and repaired GREEN preserve their exact producers and source. The reviewer also freshly compiled the unchanged pass 1 public oxml and Native carriers against the authenticated restored libraries. All four oxml observations are valid/reparse, and all three Native observations save/reopen |
| Guard/Source layer | Reviewer directly executes the identified restored test binary with `fx342_revision3_challenges`: both tests actually pass, child 0. Five lexical variants include opposite quotes, spacing, attribute ordering and retained descendants. Source closures remain literal |
| Border corpus | Sixteen actual repaired observations succeed. Twelve Word-border cases remove only the redundant binding, four foreign cases retain required rebinding. Independent inspection confirms both producer carriers survive in each of the four duplicate cases |

The reviewer's focused public consumers and direct test execution are recorded
in `R/INDEPENDENT-CHALLENGES.json`. No producer tree or target was written.
The corpus/package authentication is in `R/CORPUS-AUTHENTICATED.json` and
the full named-outcome comparison in `R/BROAD-COMPARISON.json`.

The surgical removal preserves qualified meaning: it tests the decoded Word
namespace value, preserves unrelated declarations and opaque payload, and
leaves non-Word and foreign/rebound roots intact. The border change reuses the
existing merge and source-accounting paths. It does not alter border ordering,
selected-border policy or the F355 post-writer restoration boundary.

## Mutation evidence

I authenticated the actual retained result logs and source restoration records,
including actual child statuses and semantic outputs, in `C3/mutants/SUMMARY.json`.

- K1/K2/K3 change exactly 52/16/2 public legs on revised source.
- K4 changes zero original public legs. Its two direct guard/Source assertions
  actually fail with child 101. This closes the formerly undistinguished direct
  precondition layer without inventing a public-corpus kill or equivalence.
- B1 removes only the border helper call. It fails exactly twelve Word-border
  controls while preserving the four required foreign bindings. The reporter's
  exit 0 is not called a semantic pass for those failed namespace criteria.
- After exact restoration, all 359 frozen inputs match, the original corpus
  has zero changes, both direct tests pass and all sixteen border criteria pass.

The distinct results support the repaired mechanisms and their boundaries.
No new mutation campaign or broad suite was repeated solely for this review.

## Expanded expected hash delta

I independently ran the unchanged harness's fingerprint collection over the
retained Base and revised samples, without regeneration or baseline writes.
All 49 freshly generated historical Base entries equal the checked-in
baseline. Revised samples differ in exactly two XML leaves, with all other
47 entries and every PNG/PDF fingerprint equal.

| Leaf | Base to revised hash | Exact deletion proof |
|---|---|---|
| `feature_showcase:word/document.xml` | `ad275d2e793fadbea37ca8c4a8d02890cae85caa0ff4326432e61f582ec148d0` to `30476261371921b0b3e3320d1151f3d4aef1f84384c138fd7f2e2ed5b65d8466` | 33157 to 32660 bytes. Four Word declarations on `w:tabs` and three on `w:pBdr`, with no other byte change |
| `report:word/document.xml` | `33c069df26f72df9963e86ff8e050a57bd25c38ae05061098020a210d1c32824` to `3400b81b157e71a86d72bc1d4ff8d7d3d60efcc92c23d09a0ad65c8d342b0760` | 14308 to 14237 bytes. One Word declaration on `w:pBdr`, with no other byte change |

This expanded declaration is within the adopted all-retained-child scope and
is independently reviewed here. The previous four-tabs-only approval does
not supply its review. The plan at `:190-200` now declares the exact two-leaf
change. The original checker code is unchanged. Its adapter only adds the
required explicit manifest and locked/offline/jobs flags to Cargo.
The retained checker actually exits 1. That remains distinct from reviewed
expected-delta accounting under `.claude/commands/verify.md:135-142` and from
final full-gate acceptance. Every additional or unexplained delta still fails.
All 49 baseline entries remain at SHA-256
`a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`.

## Integration and Python provenance limits

The actual initial revised whole integration result is **586 passed, 7 failed
and 8 ignored**, child 101, across 601 named outcomes. Artifact
`6e83553e451b4dce1f17abe914daf02e31b7180eb41d4eb5233a58b1b9f841db`
and its source guard authenticate. It is not a green whole-binary result.

Four renderer controls were interrupted after their verified task-owned
launchers stalled. Their retained directories demonstrate distinct profile
and output paths. Live argv was not captured, reconstructed arguments are
labelled, and no profile collision or product regression is inferred. No
renderer cleanup or unrelated application termination occurred in this review.
Those four cases remain unverified final debt.

Two conformance failures actually selected generic system Python 3.9.6 and
failed to import tomllib. Correcting PYO3_PYTHON alone would not fix that child
selection. The retained direct reproduction and pinned Python 3.12 self-test
are real and distinct from a complete Rust caller outcome.

The private `C3/HANDOVER.md:11` says both named Rust Python-consuming callers
passed. Reading that as both failed Rust conformance callers would be
incorrect. Its exact wording does not say that both conformance cases passed.
The two actual corrected Rust receipts name:

- `public_authoring_conformance_harness::public_fixture_rejects_base_package_raw_xml_or_private_oxml_dependency`, the integration self-test caller, passed.
- `document::tests::word_and_powerpoint_chart_pixels_are_identical`, the Native chart-pixel caller, passed.

Neither receipt reruns
`public_authoring_conformance_harness::sanitized_public_authoring_fixture_passes_every_conformance_stage`,
which invokes the public conformance mode. That named case remains pending,
alongside the separate legacy CLI export limitation. It is not covered by the
other caller's success. The canonical plan at `:289-300` accurately preserves
the pending generic-Python public case and does not aggregate the follow-ups
into a fake green whole run. Consume that canonical qualification and these
exact caller names rather than a broader interpretation of the handover.
The two corrected receipt log hashes and actual
test names were independently checked. No fictional second conformance pass
or new source finding is introduced here.

## Boundaries and conclusion

The declared provider contract and spec/consumer map are consistent after the
repairs. HLD 04 and the F320 historical-plan annotation remain the approved
impact list. Actual strict clippy is library-only, and rustfmt covers the two
changed product files. This does not discharge future implementation's
all-targets/scoped checks or a full workspace gate.

Actual claim-Base/provider re-pin, asserting shipping tests in existing test
owners, independent implementation microscope and completion checks remain
required. Final integrated verification, Python/binding, CLI/WASM/native and
the stated oracle union remain pending. F354/F355 are not completed by this
review. Source changes invalidate affected observations normally.

The revised contract supports approval with these explicit boundaries.
The independent review phase ends here and returns canonical ownership to INT.
