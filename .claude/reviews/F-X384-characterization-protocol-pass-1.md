# F-X384 characterization source and protocol pass1

Independent nonauthor static review. Result: **2 defects, 0 smells, 0 nitpicks**. Root registered D1 as Q-S961-INT-211 and D2 as Q-S961-INT-212 after the completed assessment. Neither finding is an executed F384 product failure. The frozen proposal has no source-application, control, compiler, selected Native run, native Word or feature/provider acceptance credit.

## Assessed identity and scope

Read `/private/tmp/s961-f384-characterization-proposal1/HANDOVER.md` first, then the preservation and source-coverage records, revision2 characterization contract, full candidate insertions and actual surrounding source, literal case matrix, fixture bytes, application script, controller and adverse-control obligations. Relevant workflow, design, risk, differential, HLD and voice instructions apply. This is a review phase. It does not amend the private packet or the product plan.

The packet manifest is `ad7af1a6b765453c2c8c8fdd53c66400884a99b41611de2afad7941acb6e3437`. Independently authenticated all237 regular payload members,4751132 bytes, with exact membership, sizes, SHA256, permission/full modes and declared copied-file mtime metadata. The manifest excludes only itself. The preserved revision2 has13 members with exact original bytes and permission modes. Its recorded original physical identities are distinct from the new copies. This review does not claim the copies have their originals' inode or mtime.

| Assessed member | SHA256 |
|---|---|
| HANDOVER.md | 567bc8d7681eb7b83cfc22042999c2d0d805902d36e76f2c7143a4db87e14ef4 |
| Original comparison.rs | 23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3 |
| comparison.rs.PROPOSED | e5ec5562d66a5e5a8c554cfbf76b3a699708ce45369f2831ed26c7b0c2ab7f4d |
| SOURCE-EDITS.json | 74e41a20f7a87b15d7973601c7e2d99a2cb04e40367fe5f57de0b109d44db04f |
| TEST-INSERTION.rs.txt | 8df7620c6bb72ab6b1cc80535f92aa1586107c2605543f5bbba2cdfed843b73f |
| CASE-MATRIX.json | 0178c35698a7444b543d67ff6caae6e905f0ee28315c5641610633ed0a5e8f2f |
| controller.py | 1c32dabe093746f170870abfdd5adbf4ef318cb31c5e4d2580cb7085c3cfb423 |
| derive_snapshot.py | c0182fe916f158e28f8ca611493c4edb12f08a7d8bc62351b02cf25e1ffbde59 |
| BASE-SOURCE-CATALOG.json | 9cbed7b1a50aeec72cd3b4ab32379b18a4098b5b12e43053644ead8415bf3ca7 |
| PROTOCOL.md | bef358b2d85ed2f3eef6fd69f60b0b8c6ac5f9fd5e656c13463ddb28f2355829 |
| ADVERSE-CONTROLS.md | 4d7610e7f4356f4bf56e231cd8a86885a2ca044bc676d713cd72f899a80f8b04 |

Independently reconstructed all18 literal source insertions and removed their exact resulting spans in reverse order. Both complete reconstructions match, recovering every original byte. The unchanged original source was assessed through this full-byte applicability proof plus the actual affected source paths and insertion contexts. That is not a claim to have newly executed or reinterpreted every unchanged product statement.

All383 canonical product/script catalog members currently match their declared sizes, hashes and modes, total100838913 bytes. This is finite current-byte correspondence. Root owns the separate actual Git HEAD/membership observation and application grant. No Git or status operation was performed in this pass.

All288 embedded raw XML literals match the48 matrix pairs, with each pair's main/header/styles operands in declared order. All202 nonempty separately retained fixture files match those exact matrix strings with exact membership. The46 distinct nonempty XML strings were inspected across their actual owner and style differences. This is static string inspection, not an XML parser or product open.

## D1, Q-S961-INT-211, carrier is nested inside another test function

The required selector is `comparison::tests::f384_owner_resplit_characterization`, and the probe gate also requires that exact thread name. The insertion is actually before the final file brace, inside a later free test function, after the real `tests` module has already closed. The resulting inner test item cannot be discovered through the declared libtest selector. A balanced whole source and a successful insertion inverse do not establish lexical module placement.

Evidence:

- `/private/tmp/s961-f384-characterization-proposal1/before/crates/rdocx/src/comparison.rs:25306` opens the actual `tests` module, and `:32969` closes it.
- `/private/tmp/s961-f384-characterization-proposal1/before/crates/rdocx/src/comparison.rs:33379` starts the later free function `issue446_compaction_uses_source_space_ranges_and_segments`, whose final closing brace is at `:33538`.
- `/private/tmp/s961-f384-characterization-proposal1/SOURCE-COVERAGE.md:5` incorrectly describes an existing-final-test-module insertion, and `:26` declares that final-file33538 insertion point.
- `/private/tmp/s961-f384-characterization-proposal1/comparison.rs.PROPOSED:33612` places the `#[test]` item there, with its nested function at `:33613`.
- `/private/tmp/s961-f384-characterization-proposal1/controller.py:19` requires the different module-qualified selector. `/private/tmp/s961-f384-characterization-proposal1/comparison.rs.PROPOSED:143` makes hook enablement depend on that same exact selected test name.

Recommendation: in a separate author phase, relocate the exact carrier into the real existing `tests` module without adding a module, moving original statements or changing fixtures/assertions/hooks. Bind the actual lexical enclosing scope, update the insertion table, whole candidate and inverse, and freeze a successor. Require independent source review followed by separately granted check/build/exact positive list/run. No F384 compiler/list was executed here, so this finding does not claim an observed F384 zero-test runtime or borrow the separate F387 runtime as its result.

## D2, Q-S961-INT-212, application consumes mutually consistent unbound candidate inputs

The application script authenticates the manifest's hash, its own hash and the catalog's hash, but never authenticates its consumed changed-source inputs against the member rows of that manifest. It checks their consistency with a separately reread identity file instead. A coherent changed edit/candidate/identity set can therefore pass the declared grant and inverse checks while the originally granted manifest remains unchanged, then be written into the new source tree.

Evidence:

- `/private/tmp/s961-f384-characterization-proposal1/derive_snapshot.py:48` reads the manifest bytes. `:50` compares their hash and the derive hash to the grant. `:51` and `:52` independently bind the catalog.
- `/private/tmp/s961-f384-characterization-proposal1/derive_snapshot.py:63` reads `SOURCE-IDENTITY.json` without checking its manifest member. `:64` reads the proposed whole source and test insertion, and `:65` reads the edit table, again without comparing those consumed bytes to the authenticated manifest's rows.
- `/private/tmp/s961-f384-characterization-proposal1/derive_snapshot.py:68` reconstructs using the newly consumed edits. `:76` accepts the hashes supplied by the same unbound identity file and mutual reconstruction/inverse agreement.
- `/private/tmp/s961-f384-characterization-proposal1/derive_snapshot.py:77` creates the new tree, and `:81` selects those proposed bytes for the changed product source. No intervening manifest-member admission closes the gap.

A concrete static counterexample is a changed diagnostic insertion, its matching changed proposed whole file, corresponding edit metadata and matching identity hashes, while keeping the original grant, manifest, derive script and canonical catalog unchanged. The modified insertion still reconstructs and removes exactly, so the internal checks are insufficient to enforce the exact reviewed packet. No such drift or application was executed by this reviewer.

Recommendation: authenticate a cached manifest against the exact grant, validate finite unique safe member identities, authenticate every consumed application input against its exact cached member row, and reconstruct, verify and write from those same retained authenticated bytes. Bind the derive/catalog identities consistently. Reject before any tree creation or copy if any input drifts, even when the new inputs agree with one another. Add separately reviewed executable coherent-drift and valid-positive application controls under their own finite grant. Preserve failed source and all receipts rather than overwrite an old application.

Root explicitly shares this finding with the inherited F387 application mechanism. It does not assert tampering or wrong bytes in the previously applied F387 Source2. That actual383-member application was independently exact. A prior exact observed copy and this missing enforcement boundary are different claims. Historical evidence must remain intact, and any later F387 repair still needs its distinct exact source/protocol/control/application authority.

## Other assessed source and protocol boundaries

The48 literal dispatches preserve the declared M01-M20 five-owner default/Run/Word/Character families, R01-R05 actual related-header owner families, I01-I05 ignore-formatting cases, E01-E05 real word-edit destinations, S01-S09 default/paragraph-mark/linked-style contexts, and A01-A04 adjacent/foreign/post-open-malformed/late-ambiguous-field controls. No case was executed or reduced away. Source-created inputs are not native Word packages. Citations: `/private/tmp/s961-f384-characterization-proposal1/CASE-MATRIX.json:1`, `/private/tmp/s961-f384-characterization-proposal1/TEST-INSERTION.rs.txt:39`, `/private/tmp/s961-f384-characterization-proposal1/TEST-INSERTION.rs.txt:88`.

The actual source hooks are cfg(test) and gate before their added operand serialization. They use existing reached operands for body/story routes, run-source raw/typed slots, Field occurrence, prepared owner and physical-cache results, paragraph/control associations, guard segments, paired host route and actual restoration reads. They do not invoke another Field getter or source reader to manufacture a consumer observation. Original checked calls and errors remain in order. The selector does not match the existing expensive destination-diagnostic trigger substrings. Hook absence remains unobserved rather than an inferred false/refusal or read-budget result. Citations: `/private/tmp/s961-f384-characterization-proposal1/SOURCE-COVERAGE.md:9`, `:28`, `/private/tmp/s961-f384-characterization-proposal1/SOURCE.forward.diff:1`.

The carrier's package/revision/save/reopen/style observations are separately labelled and scoped. It records actual compare errors, actual revision observations, package correspondence and both independent E destinations when reached. Its isolated inherited resolver call is explicitly not proof that comparison consumed the physical parent context. Actual source/model associations and missing later observations still require independent factual interpretation. Neither zero diagnostics nor a framed row is feature acceptance. Input or carrier failure/panic is not a fabricated successful public call. Citations: `/private/tmp/s961-f384-characterization-proposal1/TEST-INSERTION.rs.txt:89`, `:107`, `:114`, `:132`, `:149`, `:165`, `/private/tmp/s961-f384-characterization-proposal1/controller.py:132`.

The classifier requires50 primary rows, declared48 ordered case ids and metadata, and exactly one reached public-entry hook per case. It separates frame collection from factual ownership, mandatory read/budget proof, feature acceptance and provider completion. Literal source and an inert classifier are not a positive physical emitter result. The future real built selected test must supply that result. Citations: `/private/tmp/s961-f384-characterization-proposal1/controller.py:132`, `/private/tmp/s961-f384-characterization-proposal1/PROTOCOL.md:11`.

The finite runtime proposal keeps separate application/runtime grants, declared exclusive Source/Target/runtime identities, five pinned tools, finite Cargo config observations, blocked undeclared environment controls, pinned Rust/Python/locked/offline/jobs2/stack/profile and only four inner primaries. The build artifact must have exact library target/profile/source provenance, be archived and positively list the exact selector before run. Raw log custody and finite admission size precede classification. Every actual supervised primary and outer helper requires its own safe actual wait qualification. Final source/packet guards and receipt/summary persistence remain distinct. Actual first exception objects and tracebacks are kept before descriptive errors, with later writer/guard/fallback faults supplemental. These are inspected source/protocol obligations, not actual process or artifact receipts. Citations: `/private/tmp/s961-f384-characterization-proposal1/controller.py:57`, `:79`, `:127`, `:167`, `:183`, `:215`, `:242`, `/private/tmp/s961-f384-characterization-proposal1/PROTOCOL.md:35`.

There is no executable adverse-control driver in this packet. The20 schedules and common actual FD qualification are explicit future work for these exact changed controller/application bytes. Historical F38720 controls do not qualify F384 automatically. New classifier controls, first-object/traceback dual faults, real ordinary fixture-child wait, writer/fallback/guard faults and unconditional restored FD ownership checks require a separately frozen independently reviewed carrier, exact Root control-only grant, actual final tool wait and independent adoption. D2 also needs the actual consumed-input coherent-drift discriminator above. No controller or application execution should proceed on this failed static pass. Citations: `/private/tmp/s961-f384-characterization-proposal1/ADVERSE-CONTROLS.md:3`, `:7`, `:19`, `/private/tmp/s961-f384-characterization-proposal1/PROTOCOL.md:23`.

F384 remains pending and unclaimed. Source characterization is not product implementation, provider completion or design approval. All A1-A12, guarded public behavior, real repaired destinations and subsequent comparison, meaningful mutants, independent microscope, five HLD files, installed consumers, Word/schema/resource/hash49/seven samples/full sprint/CI/SemVer/version/review/close remain pending. F279b/F291/F294 source and ownership boundaries are not waived. Citations: `/private/tmp/s961-f384-characterization-proposal1/PROTOCOL.md:59`, `/private/tmp/s961-f384-characterization-proposal1/revision2-preserved/PROPOSED-CHARACTERIZATION.md:3`.

## Disposition

**2 defects, 0 smells, 0 nitpicks.** Return to a distinct author remediation phase for Q211 and Q212. Preserve this packet and failed review, freeze a successor and obtain independent review before any later grants. No confirmation pass or author fixes were performed inside this review.

This pass used read-only shell inspection and standard-library file/hash/JSON/text reconstruction. No candidate function, import, AST, XML parser, controller, helper, control, compiler, Native test, process probe, source application, held tree, Git/status, HOME, Target, network or cleanup operation ran. Only this report was written under the exclusive canonical report lease. The report's explicit-file prose check is a documentation check and grants no candidate/runtime credit. End the pass and return the lease to Root.
