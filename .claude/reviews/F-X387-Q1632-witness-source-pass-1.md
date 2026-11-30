# F-X387, bounded correlation witness source review pass 1

Result: 0 defects, 0 smells, 0 nitpicks. The applied successor is a bounded test-only observation of the existing correlation failure. It is not a shipping repair or runtime qualification.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Authenticated scope

Independently authenticated all19 members of `.claude/scratch/F-X387-Q1632-witness-source1-20261130/MANIFEST.json`, SHA256 `d7eac57de9f6810623937e820aeb81fd5cb1fb0b025b57342e58c3501a2ed3b4`. The actual current worker comparison.rs matches afterimage `ccfd86f529f2ff1337db7e0a3a7376e44b376ab757daf31b6286f0f518fb4798`. All7109 current tracked-member hashes match the packet, with comparison.rs the only member changed from its predecessor. All355 source-file and30 configuration pins match the current worker.

Removing exactly the test-only caller attribute and failure print recovers the complete predecessor bytes, SHA256 `d433c107eba9fe19f3f8ad9ab0865225ffbdf01b5e8ec767ae0227c942b5fa2c`. This also establishes that all old test bodies and remaining shipping source are unchanged. No target, executable or runtime was queried.

## Observation boundary

At `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:40788`, cfg_attr enables track_caller only for tests. The cfg(test) eprintln at40869 is inside the existing zero-count or insufficient-physical-run failure branch. It reports six numeric fields: direct caller line, logical index, cursor, required count, available count and modeled run count. All values are already available at that failure. There is no XML, name, author, source text or other payload dump.

The26 current direct callsites match CALLER-LINES.json exactly. This supplies an interpretation map for a future actual caller-line observation, without selecting the caller or cause in advance. No new parser, getter, Source operation, state, counter, allocation policy or callback is introduced. The existing condition, error construction, Result and physical-count bounds remain byteexact after removal of the observation. Production configuration removes both additions, so shipping work and cost behavior are unchanged. The print is test instrumentation on an already failing branch, not resource or performance evidence.

The separate four-cell source diagnosis remains a diagnosis with an unobserved runtime cell. The patch neither repairs nor weakens its acceptance guard, changes its fixture or grants a diagnostic-order assertion pass.

## Runtime disposition

The frozen author request has not executed and its stop-first body proposal is not reviewed as an authorization. Root separately specified all four exact catalogues before bodies and continuation across independent ordinary semantic101 outcomes, without retry, while abnormal/setup/guard failures stop the epoch. This report assesses applied source only. A fresh source-bound artifact, actual per-child END and per-case pass/fail/unvisited classification remain required under Root's concrete amended request.

Old mixed7-versus6 and four-cell acceptance failures remain preserved. The original opaque and two work bodies remain unvisited until actual execution proves otherwise. No runtime, semantic RED/GREEN, caller identity, repair or source-budget result follows from this clean observation review. All original feature and final acceptance debt remains due.

Review ended without remediation.
