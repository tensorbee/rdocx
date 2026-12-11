# F-X384 characterization Source4 protocol pass 4

**Verdict: 3 defects, 0 smells, 0 nitpicks.** D1 is Q-S961-INT-233, D2 is Q-S961-INT-234 and D3 is Q-S961-INT-235. All three recommendations were adopted by Root. No candidate, classifier, application, compiler or Native operation was executed. The actual application's decoded-text reconstruction and inverse contract does not match the supplied candidate. Historical byte-based reconstruction does not supply that missing correspondence.

## Independent scope and identity

Full source-only review of the new Source4 carrier/classifier relationships and their complete application/controller composition. Read HANDOVER first, the preserved independent Source3 review, derivation, beforeimages, complete changed carrier/classifier/application sources, root-first IO consumers, source coverage, fixtures and control obligations. The reviewer authored inherited Source3 in an earlier ended normal phase and is not an independent reviewer of that inherited authorship. Source4 was authored by f375. This assessment independently reviews its new changes and their composition, retaining the independent Source3 review SHA1f9576a38da55b45bf97c98c612f134cab41b75c393b146e80e4a1fc0b09718b as the inherited base.

All references below beginning with the packet path refer to `/private/tmp/s961-f384-characterization-proposal4`.

| Input | SHA-256 |
| --- | --- |
| HANDOVER.md | 696cd3c28474398614b174b1ca532b2ec2eba06b2a3fef4a2854101fef4b33d1 |
| MANIFEST.json | c7dd517d25eb88c819acc19c43d64660fa12daab72b7da1024c83b4d736461aa |
| Original comparison.rs | 23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3 |
| Proposed comparison.rs | 66bfa072c193ccdcbeb41709866c4cc5f38a6ddff48a3633fd7101a8b530d9b6 |
| TEST-INSERTION.rs.txt | 471cd8b920562a8249a7bfc68e0d5ec6e46c87ac3cf5e76eb11e1f02484b3285 |
| SOURCE-EDITS.json | 8410ac4a7f19ca484c3a13e8a75da7949f6a7239e34472560e69205dfdd63195 |
| derive_snapshot.py | 078580a02bbf91315a5d5e040fac11c31c0a86bc7951cb8ff00596b40ffb98b8 |
| controller.py | 285a00627219e0a3f19cc2504f7b10b25c0f8ffdbe4d3ae6ed844933ea367dfe |

Authenticated all1187 regular payloads,30802376 bytes, with exact membership, hashes, lengths, permission/full modes, recorded mtimes and single-link status. All579 specifically named Source3 files including its manifest retain exact bytes and recorded modes/mtimes. All12 changed-file historical forward/inverse pairs reconstruct their respective Source3 beforeimages. That custody correspondence is distinct from D2's failed original-source application contract. References: `/private/tmp/s961-f384-characterization-proposal4/MANIFEST.json:1`, `/private/tmp/s961-f384-characterization-proposal4/SOURCE3-PRESERVATION4.json:1`, `/private/tmp/s961-f384-characterization-proposal4/SOURCE4-DERIVATION.json:1`.

## D1, Q-S961-INT-233, diagnostic values are not bound to captured diagnostic items

The classifier checks that every diagnostic has string location/message fields, then uses only the list length as the compare projection's count. The vector helper binds its opaque per-item Debug strings to the full raw Result, but never binds a diagnostic location/message pair to its corresponding captured item. References: `/private/tmp/s961-f384-characterization-proposal4/controller.py:445`, `:455`, `:483`, `:484`, `:488`.

A static counterexample starts with an otherwise complete nonempty compare observation and changes only diagnostics[0].message or diagnostics[0].location. Keeping the same length, compare_payload and actual_compare_result satisfies every affected condition. Thus metadata can contradict the captured Result while complete_public_observation remains admissible. This is a source-derived input counterexample, not an executed classifier result. The carrier emits its compact Debug projection from already captured ComparisonDiagnostic items and emits the location/message list separately. References: `/private/tmp/s961-f384-characterization-proposal4/TEST-INSERTION.rs.txt:142`, `:233`.

Recommendation: bind each location/message pair to the same already captured item through a bounded structured payload and exact raw representation, including escaping. Add no getter, Field read or product call. Require single-field mismatch negatives and valid escaped/Unicode positives. Preserve raw Results and honest false product observations. Root adopted this recommendation.

## D2, Q-S961-INT-234, candidate carrier placement uses bytes while application uses decoded-text offsets

The application decodes the original and candidate as UTF-8, inserts using decoded string offsets, removes the declared after-offset spans using decoded string offsets, then requires both whole directions to match. The carrier recipe gives original offset1361233 and after_offset1368178. References: `/private/tmp/s961-f384-characterization-proposal4/derive_snapshot.py:273`, `:278`, `:279`, `:283`, `:286`, `/private/tmp/s961-f384-characterization-proposal4/SOURCE-EDITS.json:124`, `:125`, `:128`.

The supplied candidate physically contains the carrier at decoded character1368151,27 characters before the declared1368178. The original decoded carrier position1361233 corresponds to byte1361260 because its prefix contains27 additional UTF-8 bytes. Applying the recipe as byte slices reproduces the supplied candidate. Applying the consumer's decoded-text slices does not. Both candidate and decoded reconstruction contain1547527 characters, but their placement differs. All17 other hook insertions and physical spans remain exact. Only the carrier is misplaced.

This also places the carrier before preceding closing braces rather than at the declared original module-close boundary. No Rust syntax or discovery conclusion was executed. The application would first refuse at its exact decoded inverse-location check before the first Source directory creation. References: `/private/tmp/s961-f384-characterization-proposal4/derive_snapshot.py:283`, `:289`, `:297`, `/private/tmp/s961-f384-characterization-proposal4/before/crates/rdocx/src/comparison.rs:32969`. The claim that all18 spans reconstruct in `/private/tmp/s961-f384-characterization-proposal4/HANDOVER.md:17` does not hold under this actual consumer contract.

Recommendation: preserve Source4 and rebuild a separate successor candidate using the existing decoded-text coordinate contract. Recompute the affected whole-source/diff/identity correspondence and prove forward and inverse reconstruction with precisely the consumer's units before any application grant. Do not bypass the inverse guard or repin the wrong placement. Root adopted this recommendation. No actual Source was created by this review.

## D3, Q-S961-INT-235, metadata equality accepts numeric substitutes for Booleans

The six declared metadata fields are compared using Python value inequality without matching JSON types. The matrix's ignore_formatting and real_edit fields are Booleans. Python equality treats0 as False and1 as True, including their floating-point equivalents. References: `/private/tmp/s961-f384-characterization-proposal4/controller.py:541`, `/private/tmp/s961-f384-characterization-proposal4/CASE-MATRIX.json:1`.

A static single-field counterexample changes only a complete row's real_edit false to0, or ignore_formatting true to1. The metadata comparison does not reject the substitution. Completeness is subsequently evaluated with the genuine wanted real_edit value from the matrix, so that later call does not validate the row's substituted type. Reference: `/private/tmp/s961-f384-characterization-proposal4/controller.py:546`. The actual carrier emits proper literal types. The defect is the promised independent admission boundary, not an observed carrier output.

Recommendation: require both exact JSON type and value for all six metadata fields. Include single-field0/1/0.0 substitutions and valid Boolean controls. Preserve literal metadata. Root adopted this recommendation.

## Remaining Q229 relationships and whole composition

The new bounded projections use captured Results, check length before formatting, cap4096 items,1MiB per item and8MiB aggregate, and leave raw product Results/errors intact. Projection unavailability prevents classifier completeness rather than manufacturing a product Err. The helper independently checks exact vector count/cardinality/raw Debug, state/error/cause and byte bounds. Destination scalar results require exact Ok(count), and saved package bytes must match their hashes. Equality Booleans are tied to the corresponding package snapshot hashes, with causal null for compare Ok. These source-level changes close the corresponding Q229 scalar/vector/equality gaps. D1 is the remaining diagnostic-value gap. References: `/private/tmp/s961-f384-characterization-proposal4/TEST-INSERTION.rs.txt:11`, `:142`, `:188`, `/private/tmp/s961-f384-characterization-proposal4/controller.py:445`, `:493`, `:499`, `:519`.

Q224's six common observers and independent Accept/Reject stage attempts remain. Compare Err can be an observed operation when required observers succeed. Failed save/reopen/revision stages remain actual errors or causal-unreached states, and real-edit compare Ok with saved bytes requires both independently observed destinations. Honest false equality is valid observation data. No status label alone supplies successful observer data. References: `/private/tmp/s961-f384-characterization-proposal4/TEST-INSERTION.rs.txt:157`, `:174`, `:195`, `:221`, `/private/tmp/s961-f384-characterization-proposal4/controller.py:477`, `:494`, `:507`, `:510`.

All17 hook strings and original offsets,48 literal cases,288 embedded XML strings and202 retained XML fixtures match Source3 exactly. No XML parser was invoked. Current383 catalog members still match100838913 bytes of canonical source/script inputs in bytes, size and permission modes. This finite correspondence does not establish actual Git HEAD or complete current canonical membership. Root must establish those separately. References: `/private/tmp/s961-f384-characterization-proposal4/SOURCE-COVERAGE.md:1`, `/private/tmp/s961-f384-characterization-proposal4/CASE-MATRIX.json:1`, `/private/tmp/s961-f384-characterization-proposal4/BASE-SOURCE-CATALOG.json:1`.

The complete application/controller retains root-first descriptor and ancestor barriers before grant/member reads, exact cached manifest/member/helper consumption, error-propagating directory inventory, no-bytecode conditions, first-error/close preservation and protected summary/fallback. The finite four primaries remain check, build, exact positive listing and the same retained executable's selected run. Actual source/profile/artifact identity and real safe owned waits remain required. D2 prevents those later application/runtime stages from being credited by this packet. References: `/private/tmp/s961-f384-characterization-proposal4/derive_snapshot.py:1`, `:265`, `:291`, `/private/tmp/s961-f384-characterization-proposal4/controller.py:1`, `:559`, `:581`, `/private/tmp/s961-f384-characterization-proposal4/PROTOCOL.md:1`.

## Disposition and limits

Defects:3, Q233/Q234/Q235. Smells:0. Nitpicks:0. All original20 controls, C9/C10 and Q229 relationship controls remain UNEXECUTED. The successor also needs the three findings' discriminators and a separately reviewed executable control carrier. Fresh trusted Root loader admission, separate application/runtime grants, current-source correspondence and actual final waits remain required. References: `/private/tmp/s961-f384-characterization-proposal4/ADVERSE-CONTROLS.md:1`, `/private/tmp/s961-f384-characterization-proposal4/ROOT-GRANT-REQUIREMENTS4.json:1`.

Source4's declared physical Source, Target and runtime remain UNCREATED and unobserved. This report supplies no Rust typing, test discovery,50 actual frames,48 actual calls, product outcome, Native/Python/CLI, provider completion or approval. F384 design, implementation, old/fixed/mutant/read/error/both-destination/subsequent-comparison obligations and Word/schema/resource/integrated sprint gates remain pending.

Only this report was written under the exclusive canonical lease. Review used read-only text, metadata, hashes, JSON data and ordinary string/diff reconstruction. No candidate parsing/import/AST/XML/function/control/application, process probe, actual Source/Target, Cargo, Native, HOME/held-tree, status/Git, network or cleanup operation occurred. Explicit report prose checking is documentation-only. End the pass and return the lease.
