# F-X287 public successor carriers, microscope pass 1

**Reviewed**: Immutable unapplied Python and CLI carrier copies and their exact two patches in `/private/tmp/rdocx-s961-f287-implementation-1/public-successor-preparation-1`, EXPECTED_COHORT and approved public contract. Builder/runner transport is Root's separate review. Clean Native v8 was not reopened.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. Tests remain unapplied and unexecuted.

## Defects

### D1, six read-only Document bindings are unnecessarily mutable

`/private/tmp/rdocx-s961-f287-implementation-1/public-successor-preparation-1/proposed-source/crates/rdocx-cli/tests/integration.rs:9653`

The new helper and cases declare mutable Document bindings used exclusively through read APIs. The same defect occurs at9673,9702,9713,9717 and9724 in that proposed file. `story_revisions` takes &self at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x287-codex/crates/rdocx/src/document.rs:39292`, and `footnotes` takes &self at37959. None of these six bindings is subsequently changed or passed to a mutable API. No applicable unused_mut allowance appears in the carrier.

These introduce unused_mut warnings and would fail the declared strict CLI all-target/all-feature Clippy gate under -D warnings. This is a test setup/lint defect, not an observed compile failure or product bug. Remove only those unnecessary mut qualifiers. Keep the actual mutable edited Document at9727, which performs replace_text/save. No runtime or source change was made in this review.

## Other assessed aspects

Correctness: 0 additional findings. Contract: 0 additional findings. Panics: 0 additional findings in these test carriers. OOXML: 0 findings. Tests: D1 above, 0 additional findings. Structure: 0 findings. Smells: 0. Nitpicks: 0.

The proposed Python source at18795 constructs a real V1 reference interval with exact matching B/N fields, current owner2 and deliberately different O provenance. The selector case at18813 covers N-present/lost states, all/author/date/id, immediate no-op/refusal bytes, Conservative stale paragraphs and fresh/reopened results. Shared17 changes actual revision ids only and supplies complete numeric selection, while distinct id1 remains partial. Its nine-digit token and full payload produce an actual37-character name. The ordinary-kept assertion is a neighbor-presence check, not an independent full raw-byte proof for every selector. Broader Native/source and final preservation obligations remain.

The proposed Python source at18862 consumes the exact authenticated Word A when configured, with a separately labelled source-derived fallback. It checks safe acceptance, unchanged initial reopen members, unrelated comparison and real accepted paragraph text. ParagraphRef.text is the accepted-text API at `crates/rdocx/src/paragraph.rs:2778`, so the expected updated text is consistent with that callable. It does not infer missing legacy ownership or claim destructive legacy success. Root tombstones, malformed known intervals and both author orders at18899,18926 and18949 distinguish pending lifetime, immediate-action atomicity and later settlement. Existing frozen revision tuple lengths are retention controls, not a newly claimed proof of every snapshot field.

Only future-generated marker assertions change in the affected preexisting Python Issue430 cases at17302 and17365. The original raw legacy recipes remain legacy. Cleanup checks now exclude both naming conventions. The third selected preexisting removal control stays unchanged. The original four predecessor cases retain their successful semantic preludes and intended failures. EXPECTED_COHORT declares14 actual Python instances, including two N-state and two author-order instances, rather than counting loop iterations as extra tests.

The three CLI cases use existing compare/revision commands, JSON counts, reopened Native observations and actual input/output sentinels. The forward case at9666 checks V1 P/D/O, a reference-only run physically between B endpoints inside insertion, matching N and both destination modes through all/author/date. Numeric safe acceptance and no-op/date/second-action refusal at9710 are separately exercised on the admitted legacy orphan input. This is the stated local CLI coverage, not a claim that every selector/context Cartesian combination has run. Full Native/Python/CLI final qualification remains required.

Configured factories consume the frozen six predecessor ZIPs. The public OPC fallback at9612 is explicitly a different metadata-serialization producer with the same declared story recipes. The additional no-env invocation is the SAME forward harness case, not a fourth unique CLI test or an execution of all fallback branches. Existing declared dependencies supply OpcPackage/ContentTypes/Relationships, and the carrier adds no API, dependency, module or test binary.

## Authentication and remaining debt

Manifest SHA256 is `5188e7ed8a6ff1e4b57ee130f4d093fc113ed8f0c293afcca39799682ac4c9fa`. All12 packet members authenticate, including REPORT `8406f91046edf7b22d109f9fe07f5304786801e74fa7c5f6b0128d15b871b851`. Proposed Python hashes to `b0c283cd8be62970477fee0901f37186cc3c881fcbbff20e7983b9d83a8eaf0f`, and CLI to `71bec4146f68415c34751167ecadcf5e2c05b4c0c715d1e1e85658171d253d4a`, matching the candidate pins. Original six ZIP and authentic A identities are explicitly recorded in PUBLIC_SUCCESSOR_INPUTS. Native current production and plan pins remain separately identified, not replaced by these uncompiled carriers.

This review supplies no builder/runner admission verdict, installation, import, compilation,14/3 runtime result, no-env result, lint result or final acceptance. Root separately owns the finite transport audit. After separate remediation/adoption, actual ordinary producer/admission, public membership/results and affected checks remain necessary before prepare/handoff. No Native result is rerun or retroactively rebound here. All original45A/14G, legacy boundaries, max37 native family, Word-save, SDK, typing, package, WASM, hash and full sprint debts remain.

Only this review file was written. Return control for separate remediation.
