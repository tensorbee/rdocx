# F-X380 initial test source review, pass 2

**Verdict: 0 defects, 0 smells, 0 nitpicks.** The actual Source2 local import closes pass1 D1. This is affected static preflight, not a compiler grant, input admission, semantic RED/GREEN, Source qualification or implementation approval. The separate Q1370 LOCAL coverage gap remains open.

## Scope, identity and independence

Read the Source2 HANDOVER first, REQUEST, complete forward/inverse source patches, before/after full source, preservation and actual source/configuration maps. Read the prior initial-test-source-pass-1 report, SHA81cf prefix, and authenticated the unchanged original37-member Source1 packet. I did not author Source1 or Source2. Only this report and the separately assigned Q1370 review are written. No worker/source/scratch/canonical/status/target/process/Cargo or UI changes occurred.

The Source2 packet manifest is4234c507699e25afbbab5ead7bf40753f21d9a62fd52e27eea4dc74eebf3a3ab, with21 payloads. All bytes/hash pairs authenticate. Source1's37-member manifestbb17701668b14a206097e9c5076e81c3c2235b4645b39dd932b766bff5bb26fd also authenticates. The pinned actual worker is /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x380-codex. Worker document.rs equals the Source2 image ec38139fceb69e69eeba9cc5c6205aec97eda9e6c061a1f798cd3911424769dc,5211176 bytes. Its recorded Base/HEAD is278c32c5a80a9ab564802813feeea9215d314379. I used authenticated recorded branch information without issuing a status or target query.

All7188 actual tracked files,24 Native files and30 configuration files match the supplied Source2 maps. Only document.rs differs from the Source1 tracked map. Current canonical plan3bd634a369129519e4b13409d3ca6e15f2ea04f0d53b86590a59a76e56e21b86 matches PLAN-CURRENT. Source1's historical claim/plan/map evidence remains distinct.

## D1 closure and preserved assessment

At frozen worker crates/rdocx/src/document.rs:65395, archive now imports sha2::{Digest,Sha256} in its own lexical function scope. Its Sha256::digest call at:65422 can resolve the existing concrete hash type and required trait. The import is before its ordinary optional-environment branch, so no conditional scope hides it. No hash input, byte-to-hex conversion or archive expectation changes.

Independently removing exactly that import and its separating blank line recovers the complete Source1 image44f8155fe8d85f9dc4a1630572fd2903d2b7590f31ea987d88b1f0abfb1c0bd3. Removing Source1's unique full test insertion then recovers the entire original248ddccf02b9aab5ec66608a7fb994575f57e16603a16d94267910f4169a824f. This establishes actual preservation of all fixture factories,24 labels, stage/subcase/catch/oracle paths, old F37832 assertions and shipping bytes. The prior full source/matrix assessment remains applicable through those authenticated unchanged bytes. This pass does not present a fresh unchanged full review as additional implementation evidence.

## Findings

Defects:0. Smells:0. Nitpicks:0. The reported local import defect is closed at static source level. No compiler was invoked and no actual successful build is inferred from a source-level name-resolution correction. The author's recorded rustfmt/diff/inverse checks remain static evidence.

## Remaining gates

Root must explicitly dispose the qualified baseline scope with Q1370 retained as LOCAL-unqualified, then separately grant any compiler execution. Any authorized build must bind Source2's actual current tracked/Native/config/ambient inputs and actual artifact, positive exact catalogue and sole body. No stale Source1 artifact, automatic retry, repair or build failure may count as semantic RED. All24 admitted results/tails, actual Source/current-frame work and publication observations, fixed qualification, sensitivities/restoration, installed SAME-INPUT Python LOCAL, microscope, HLD, integration and final riders remain due. F374 is not unblocked by this report.

END affected source review.
