# F-X375 outcome admission design pass 1

Reviewer: independent Codex nonauthor agent.

Verdict: 1 defect, 0 smells, 0 nitpicks. This is a bounded design-support assessment. It does not approve executable Code4, actual full70 evidence, a build or F-X375 completion.

## Scope and authentication

Read `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md` first, then the complete proposed schema and the pinned Source3 controller, carrier, helper and actual receipt sources. The readiness manifest SHA-256 is `9cadd7f21a40de51a2fb5882176a2e8d643241b9019f6bfc775deaac78880515`. Its two payload members total 165536 bytes and match their recorded hashes and lengths. The schema SHA-256 is `d220149eefad9f69ba87ef95a9ce1d7bfee6c6c9e8bb3df2013a201a778f86bc`. The handover SHA-256 is `e8c5310b891d28a3046132d10d2d8121106c91ae1313cc0fa333f4fb830dc411`.

The pinned historical carrier is `/private/tmp/s961-f375-installed-full-controls1`, with manifest `43b33476b46e1fd9ac63a8f3757b4f90bbe7fa225d2e605fcdf24045c182fb0f` and Source3 identity `19d6b719b6522746d4a45a85a44db08e6da56d7f589efd5dbe986aa169bf0b97`. Direct read-only hashing reconfirmed controller `dfb9200e608c7d2606295d1f5fbdaaed6a1d03f81cc31fa1e070cd8126844fd7`, ROW-MAP `0886cfce3dcdbe4924c2ecb21a4f3e0b43385030ac0ee7d3dd207f5fba7b17e9`, actors `b1ab4168e788e26edc56733debfa3140d003739ad1e65e862a492aa3767fe8b5` and helper `4c2abde20ad682f71e0cace3062b99db1d5ac64e8caa0489bc040d1a768e5e7a`.

JSON source inspection compared the draft's 70 ordered rows and 106 ordered variants to that historical ROW-MAP. All matched. Its 104 ordinary alternatives and exactly two named exception alternatives were inspected, and all 281 local schema references resolve to defined names. These are source/data checks, not execution of a schema validator or an adoption helper. An initial metadata-reader assumption about the manifest member container failed before any write. Repeating the authentication with its actual list representation succeeded.

Root has since disclosed that the separate Carrier2 work now has 131 variants. The historical 106-variant draft and its old pins require refresh before Code4 review or actual adoption. That acknowledged refresh debt is not a newly discovered defect or evidence of a passing current campaign. This review does not inspect or adopt Carrier2.

## Defects

### D1. Close the representation of ordinary child waits separately from supervised group leases

The schema's `safe_owned_direct_waits` accepts only `safe_wait` entries at `/private/tmp/s961-f375-outcome-admission-readiness1/OUTCOME-ADMISSION-SCHEMA-DRAFT.json:5146`. That definition requires `leaderReaped`, `groupGone` and `leaseReleaseSafe` all true, with their source explicitly the exact referenced actual receipt at `/private/tmp/s961-f375-outcome-admission-readiness1/OUTCOME-ADMISSION-SCHEMA-DRAFT.json:410`. Those fields and a `timed_out` field are mandatory at `/private/tmp/s961-f375-outcome-admission-readiness1/OUTCOME-ADMISSION-SCHEMA-DRAFT.json:432`.

The actual ordinary direct-child receipt shapes differ. Cargo's receipt records PID, exit, actual wait, passive TERM and spools at `/private/tmp/s961-f375-installed-full-controls1/source3/cargo_shim.py:261`. Its child is launched without a separate session at `/private/tmp/s961-f375-installed-full-controls1/source3/cargo_shim.py:231`. The actor wrapper's receipt records PID, actual wait, exit and stream lengths/hashes at `/private/tmp/s961-f375-installed-full-controls1/actors.py:177`. The protocol ps observer records exit, actual wait, capture completeness, unresolved ownership, signals, bytes, hashes and local failures at `/private/tmp/s961-f375-installed-full-controls1/source3/protocol.py:469`. These are not receipts asserting that each child owns a separately completed group. In contrast, the supervised helper explicitly calculates the group closure and release-safety fields at `/private/tmp/s961-f375-installed-full-controls1/helper/sprint_workflow.py:4809`.

The handover correctly requires every directly owned process and observer in a complete finite roster, with authentic safe results for all non-exempt waits at `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md:47`. However, it does not close how an ordinary direct-child result is represented relative to the group-only `safe_wait` type. Treating that array as all direct waits would require nonexistent fields or an incorrect group claim. Treating it as helper-only and placing ordinary waits solely inside the referenced roster can be valid, but that scope and the ordinary receipt acceptance rules are not specified. The generic roster evidence reference at `/private/tmp/s961-f375-outcome-admission-readiness1/OUTCOME-ADMISSION-SCHEMA-DRAFT.json:5152` alone does not resolve this interpretation.

This is a contract representation ambiguity, not a claim that an implemented validator has failed or that no shape-valid JSON document can exist. The schema explicitly delegates semantic correspondence to Root. That future checker still needs one closed interpretation of which actual receipts its collections represent.

Recommendation: distinguish supervised leader/group leases from ordinary direct-child receipts, preserving each receipt's actual fields and identity. Either give ordinary waits their own finite alternative or explicitly limit `safe_owned_direct_waits` to supervised helper leases and define the complete ordinary-child roster contract beside it. Require actual child reaping and capture/error completion from the appropriate original receipt, then separately require group closure at its owning resource boundary. Do not manufacture historical group flags, omit ordinary children, or broaden either named historical exception. Include refusal controls for an omitted ordinary child, an unobserved ordinary wait and a fabricated group-owner receipt.

## Other assessed boundaries

The draft correctly avoids an aggregate all-clean adoption claim. It preserves original carrier outcomes by reference and holds automatic production adoption and real build authorization false at `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md:25`.

The only intended historical exceptions are S24 finished-owner and S28 default. S24 retains the unfinished inner lease and unobserved inner wait. S28 retains the reaped leader, false group/release flags and unobserved bounded-member direct wait. Later quiet closes a resource boundary and cannot rewrite either historical result at `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md:33`. Ordinary variants, including S24 stale-start, have no exception slot under the historical schema source mapping.

Root must derive a complete finite resource roster, authenticate actual observer receipts, prove quiet before dependent work from actual records and frozen sequential control flow, and observe final resource closure separately at `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md:47`. A late census cannot repair already launched dependent work at `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md:50`. Unknown resources, missing observer evidence and unresolved groups refuse adoption. The design preserves the helper's sole bounded known-group TERM authority and prohibits KILL, unknown-process signals and wrapper group rescue at `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md:38`.

The proposed schema proves shape only. Its asserted constants do not authenticate files, demonstrate waits or establish chronology at `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md:42`. The Code4 callable is an unimplemented placeholder at `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md:63`. Whole-source applicability, independent changed-admission review and actual focused positive/negative controls remain explicit future gates at `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md:72`. These pending gates are not counted as implementation findings in this design-only pass.

Source2's actual53 credit remains under its original identity. Q162's individual real production direct-probe evidence remains UNOBSERVED at `/private/tmp/s961-f375-outcome-admission-readiness1/HANDOVER.md:76`. This review supplies no substitute evidence.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Execution and custody boundary

No candidate function, controller, schema validator, process probe, Cargo, uv, import or install was executed. No actual outcome adoption record was filled. All prospective full70/admission controls, current Carrier2 applicability and actual Root adoption remain pending. No Source, Git/status, HOME, Target, cleanup or runtime state was changed. The only written file is this report under Root's exclusive report-only lease. Return control to INT for registration and remediation.
