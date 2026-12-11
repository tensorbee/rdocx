# F-X387, Q2288 raw and typed order contract, pass 4

**Reviewed**: Sealed revision4 proposal only, one 97-line proposal with 19501 bytes, against the immutable 4740913-byte R3 work in progress and the actual lower-reader inputs. This is an independent contract review, not an applied implementation review.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Custody and contract

Read HANDOVER.md first. Authenticated all six actual MANIFEST.json members and all ten INPUT-PINS.json inputs. The manifest SHA-256 is 549104e2ca39ac93b9dd7563c954b9cd35f1210a9480e3920714d53f3d43147e. PROPOSAL.md is 19501 bytes with SHA-256 ef70b58f82a475c2a2cb2158f217ed03abef61eb907878c6f96a65b0e9fcdf54. Frozen comparison.R3-WIP.FROZEN.rs is 4740913 bytes with SHA-256 6d7aa63ff29b75263fda63dde0a46cc5092a66c826974ad67eebf2e091df6e84. Frozen progress is 474467 bytes with SHA-256 ca13aae6605e61ea28c23b669f4566527fd1732a4e68ed527255e3b217d515ab.

The operative input plan is 1673436 bytes with SHA-256 c0291b986907460cce6b63381d61c4626b2232788926e7d7de5ea3f5d585cd67. Read its actual adopted Q2274 and Q2284 amendment and retained the prior paired-invariant contract. This review assesses the proposed finite refinement to that amendment. It does not treat a not-yet-adopted proposal as current implementation authority.

References below use packet-relative names under .claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/REVISION4-PROPOSAL-20261203 unless a different packet is explicitly named. Lower text and revision are the authenticated REVISION3-PROPOSAL-20261203 copies with digests 064e03fc and 0edb5ed0. Lower document is the pinned c501e844 copy. No moving worker source was used for this assessment.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Paths and invariants checked

### Ordered decision before old typed consumption

The actual model retains distinct typed slots and raw ordinal/boundary rows at comparison.R3-WIP.FROZEN.rs:15757. The old semantic slot operation at comparison.R3-WIP.FROZEN.rs:21385 chooses the next typed slot without testing the next raw boundary. The current R3 ordinary-text fallback at comparison.R3-WIP.FROZEN.rs:24578 first performs that operation, then examines raw only when its semantic Option is absent. Consequently a raw Empty t followed by a typed t can consume the later typed row before R3 considers raw. The proposal identifies this concrete shared-helper cause at PROPOSAL.md:9.

PROPOSAL.md:15 places separate Copy counters and a sticky failure bit in the existing real Run cursor. PROPOSAL.md:19 requires source selection immediately after the existing bind and before old counters mutate. PROPOSAL.md:25 selects actual Empty Word t raw at the exact independent boundary before considering typed. PROPOSAL.md:27 blocks typed consumption behind an earlier or current unconsumed raw row. This excludes skipping an inconvenient raw neighbor or selecting a later same-name typed row. Properties, actual Run start, path, model ordinal, physical source and qualified cached event remain required. Neither name equality nor a pointer key alone becomes source proof.

### Once-only helper closure and old semantic behavior

The concrete caller census at PROPOSAL.md:35 covers both scalar readers, opaque and nested readers, the old opaque typed fallback, both property paths and both close paths. The actual frozen seats include special scalar comparison.R3-WIP.FROZEN.rs:23557, nested Field comparison.R3-WIP.FROZEN.rs:24048, ordinary t comparison.R3-WIP.FROZEN.rs:24578 and opaque comparison.R3-WIP.FROZEN.rs:24714.

The proposed tuple handbacks preserve the first member as the exact old semantic result. The independent second member controls source admission. PROPOSAL.md:29 and PROPOSAL.md:37 explicitly prevent the old opaque-to-slot fallback from making a second independent decision. Genuine commentReference aliases require the actual raw ordinal and typed raw_alias. Nested source rows require the real next field slot and child occurrence. Old pending assignments and semantic atoms remain driven by old returns. Missing actual ownership fails independently, while semantic cursor failure does not erase a valid independent source decision.

### Post-semantic fallibility and storage

PROPOSAL.md:19 and PROPOSAL.md:21 require old semantic execution even when optional source preflight fails, with source commit only afterward. For Raw Empty t, PROPOSAL.md:47 replaces the R3 opaque mutation with one fallibly reserved real source-only row after the old body. The actual raw ordinal, property and source interval are retained. No semantic Text, alias, display atom, scalar range, witness or source credit is fabricated. PROPOSAL.md:49 advances the independent raw cursor only after the row commits, retains reached work and makes loss sticky. Later success cannot clear that loss.

The proposal explicitly bills actual additional current_run layout and map storage, source-row capacity and initialized storage separately at PROPOSAL.md:75. It requires checked reached binding/policy work and forbids duplicate billing of old rows, strings, parser bytes or model construction. This is a concrete accounting obligation for the future implementation, not a measured result in this review.

### Close, packed Runs and actual ownership

The frozen close helper at comparison.R3-WIP.FROZEN.rs:21489 and actual Empty/End seats at comparison.R3-WIP.FROZEN.rs:23898 and comparison.R3-WIP.FROZEN.rs:25038 establish where the proposed source closure belongs. PROPOSAL.md:55 uses independent exact counter lengths, pending state and actual model/property/source intervals while retaining old mutations. PROPOSAL.md:57 distinguishes missing bound ownership, a known zero-child Run and an inactive instruction-only Run. It explicitly checks already-bound source rows after packed Field completion changes the active phase. Empty events close immediately, while started empty Runs close at their actual End.

PROPOSAL.md:59 retains the existing owner traversal before semantic vectors move. It separately requires missing-owner and Run-count completeness and preserves the old semantic count effect only under its old predicate. Explicit empty root model coverage can establish run-free completion. Absence of a model or a getter row cannot.

### Empty Run producer and admitted boundary

Lower-text.FROZEN.rs:28371 unconditionally pushes the parsed Started Run. Its Empty branch at lower-text.FROZEN.rs:28907 instead reaches raw paragraph capture at lower-text.FROZEN.rs:29005 for an Empty r. These are different actual producer shapes. The proposal correctly withdraws the earlier duplicate characterization and restores both as genuine controls at PROPOSAL.md:63.

The frozen boundary producer comparison.R3-WIP.FROZEN.rs:21791 requires eligibility, known Run attributes and explicit model coverage containing no Runs before it pushes its actual EmptyRun fact. Its existing actual call precedes semantic empty_run at comparison.R3-WIP.FROZEN.rs:23845. PROPOSAL.md:67 requires a handback from this real producer, valid only after its real validation and push. PROPOSAL.md:69 explicitly excludes unknown attributes, missing coverage, nonempty model coverage and failed boundary construction. This is a precise bare raw-boundary proof, not a fabricated CT_R or blanket model-None success. PROPOSAL.md:71 retains readonly boundary significance and does not claim that EmptyRun presence differences become editable.

### Controls, old guards and evidence boundary

PROPOSAL.md:81 preserves the same 42 selectors, old 35 prefix, seven new whole controls, 37 empty initializers and 41 facade bodies. The required mixed-order matrix at PROPOSAL.md:83 discriminates raw-before-typed, reverse order, alternating and adjacent raw, scalar neighbors, attributed shells, wrong order/name/path/owner and repeated raw ordinals. It also requires old raw representation and old semantic incompleteness assertions. This would reject an implementation that merely accepts all empty scalars or clears old pending.

PROPOSAL.md:85 requires genuine all-form public lifecycle, both resolutions, real revisions, save/reopen and independent package facts. PROPOSAL.md:87 preserves independent qualified attribute and presence refusal. PROPOSAL.md:89 faults the actual mixed-order reserve after old semantic work, retains atomicity and reached work, and exercises packed close and missing ownership. Direct helper-forced success cannot replace those public paths.

The single Q2284 same-form exact message exception remains explicit at PROPOSAL.md:95. Every other old negative predicate, fixture, expect_err, package snapshot and production error order remains unchanged. Selected ordinary real IDs, checked-host physical association, nested transfer/discard, original-package roles and the narrow existing encoding domain are retained. There is no new parser, per-pair source scan, lower edit, facade edit, public API, capability or observer.

## Not found and outstanding qualification

No additional contract contradiction, source-order ambiguity, unsupported producer premise, lost caller, error-priority change, structural violation, accounting waiver or weakened test promise was found in this bounded proposal. Correctness, contract, panic and fallibility rules, OOXML representation, tests and structure were assessed against the actual cited sources.

The actual historical Native42 result remains 39 PASS and 3 FAIL. R3 WIP remains uncompiled and unrun. This clean contract review does not qualify its implementation or predict a future result. Root adoption, normal source grant, a frozen meaningful implementation, genuinely independent affected microscope and the fresh complete 42-body batch remain required. Source/context, normalizer, provider, client, resource and final sprint gates remain open. No product or runtime action was performed in this pass.
