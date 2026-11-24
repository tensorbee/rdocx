# F-X394 Q530 and Q532 metadata oracle contract, pass 1

Independent contract assessment. Defects: 0. Smells: 0. Nitpicks: 1.

## Scope and authentication

The q511 author produced this contract. I did not author it. I independently assessed earlier F394 UV source candidates and actual runtime epochs, including saved117. Those ended assessments are comparison inputs here, not a new runtime certification. Adjacent namespace and F362 design authorship does not certify any provider in this pass.

Read HND first, the complete CONTRACT, SETTINGS-PROJECTIONS, CURRENT-AUTHORITY, PINS and the actual frozen source needed for comparison. The five-member manifest is `bb5313733bfc99f324e736dc0f748022ad26fa6e1638412cc37b048ddd995605`. All five member sizes and hashes match. CONTRACT is 18,789 bytes with SHA-256 `e8d2080a96d5e23c9b291669df9ccbf77ac8d20085f43555dbf8c18b00df39d9`. All twenty PINS records match, including current F394 plan `5ed2cba2fb2f7d493bd567f5043a91e5289185d234e6d1b97e2e3e569850d068` and progress `f494f1f4fb4eb0c5f0d3f5793dd3d26ac3c93e9ab2b521aece03d5a3139fe2c5`. All 27 immutable saved117 runtime members authenticate. No executable was run.

C denotes `.claude/scratch/F-X394-q530-metadata-oracle-contract-20261121/CONTRACT.md`. N and S/T/F/A/Core denote the exact Native, Settings, Theme, FontTable, AppProperties and CoreProperties files named in that contract's source key and PINS. The required report was absent and untracked before review.

## Findings

### N1, setup boundary cites post-operation diagnostics

`.claude/scratch/F-X394-q530-metadata-oracle-contract-20261121/CONTRACT.md:48` cites N:59284 to N:59288 for the held snapshot and N:59304 to N:59312 for observation-state fetch/arm. In the exact pinned Native89b21aad image, held_package is cloned at N:59276. N:59284 to N:59288 are KEEP assertions and a held-scan check. The actual observation states are fetched at N:59291 to N:59292, the guard begins at N:59295, the counters arm at N:59298 to N:59299 and the subject operation executes at N:59300. N:59304 is already the post-operation diagnostic continuation.

Correct the numeric setup anchors to the actual held snapshot and pre-observation interval. Preserve the explicit semantic rule in the same paragraph and C:52: the owned authored snapshot, baseline parse and both fixed-profile validations occur before fetching/arming observation. This is a citation nit, not a defect in the selected Settings-only baseline strategy or evidence that setup has executed.

## Substantive assessment

The representation diagnosis matches S:510 to S:551. Derived equality includes exactly 34 stored typed fields plus private tally, diagnostics and retained source. S:1622 to S:1642 establishes authored compatibilityMode15 but does not create parsed retained source. S:828 retains the successfully parsed source bytes. N:30334 to N:30340 reads the actual relationship-resolved settings part, and N:30604 creates its new Arc. The fixed fixture has settings_owned false, so constructor versus reopened parsed equality is not a sound unchanged-metadata oracle.

Every SETTINGS-PROJECTIONS entry names a real public getter, and its 34 field names match S:512 to S:545 exactly. The 29 nullable getters, two defaulted bool getters and three list getters cover the fixed profile. S:1781 and S:1896 collapse omitted and explicit-false presence, as the contract discloses. Comparing the complete current parsed value against the independently held original-part baseline retains the stronger private-state check. A full owned authored clone independently protects held settings without relying on shared Arc identity or inaccessible fields.

The selected baseline uses the original held package part, not current output. Its returned CT_Settings owns source storage and outlives the immutable setup borrow. No parser-built main-document expectation is introduced. Actual setup allocation and failure remain genuine setup effects. C:54 and C:69 disclose same-parser dependence and its limits. S:2163 to S:2165 confirms why serialized bytes alone could hide typed state. The source-retaining rewrite helpers at S:1177 to S:1195 do not provide a public source-stripping setter, so the rejected clone/setter shortcut is correctly excluded.

Q532 is supported by A:157 to A:182. Existing handwritten PartialEq compares all 21 public fields plus extra_xml and extra_namespaces, excluding only internal child_order. The added semantic equality is complementary to the existing emitted-XML equality, not its replacement. The constructor and reopen use the actual imported AppProperties type. The correction needs no product getter, parser, private-field access or public API.

The adjacent metadata distinctions are coherent. Theme office_default already parses its embedded bytes at T:566 to T:568, and the constructor FontTable already parses its embedded bytes at N:27856 to N:27860. CoreProperties derives equality over its 15 public values. Keeping these full comparisons does not repeat the Settings authored-versus-parsed mismatch. Theme and FontTable serialization is not treated as a retained-source getter. App emitted equality remains alongside its semantic check. Later actual failures must still stop at their first genuine boundary.

## Disposition and limits

Zero defects and zero smells. One citation nit requires the finite correction above. The substantive Settings-only exception, full parsed and authored state comparisons, all 34 fixed semantic projections, real Arc and package provenance, and added App semantic equality are consistent with the selected contract.

Saved117 remains failed at settings equality. This review does not qualify any previously unvisited tail, produce Source readiness or authorize implementation. Fixed inputs, every 482/478/475 literal, all old twelve cases and 723 Native tests, production bytes, observers, cache and identifier checks remain protected. No source, live tree, target, Rust, runtime, shared state or policy selection was changed. Review ends with this report.
