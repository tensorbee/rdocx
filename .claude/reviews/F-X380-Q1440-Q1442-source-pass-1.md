# F-X380, Q1440 and Q1442 affected source, pass 1

**Reviewed**: Independent affected source preflight of different-author edit-contract1, manifest30 ec7f8eb5ac0442a058f913902baae74821324be5c54e4c8d6bb4fcf75d5bbb0f. Scope is Native/Python D0 domain correction, retained unique-ID controls, setter Rustdoc and exact preservation against approved b607012b. No source or runtime operation is performed.
**Verdict**: 1 test/consumer-domain defect, 0 demonstrated production defects, 0 smells, 0 nitpicks

## Defects

### D1, Python's serialized duplicate fixture refuses before a document or captured setter owner exists

`.claude/scratch/F-X380-Q1440-Q1442-edit-contract1-20261129/test_core.py.after:27353`
`.claude/scratch/F-X380-Q1440-Q1442-edit-contract1-20261129/test_core.py.after:27229`
`crates/oxml-opc/src/relationship.rs:247`

Python D0 still expects Document.from_bytes of fixture(duplicate=True) to succeed, then capture hyperlinks/paragraph/run views and reach the styles-prefixed setter refusal. The fixture writes two qualified Relationships entries with the same actual rIdInventory into the serialized package. Relationships::from_xml rejects that duplicate with InvalidRelationship during OPC admission. OpcPackage reads that .rels member at package.rs741, and PyDocument::from_bytes at binding document.rs13505 invokes the ordinary Native reader before from_document or owner capture. The new inventory predicate cannot be reached first and must not bypass this old parser guard.

The two Native/Python preparations are different states. Native D0 opens a valid unique-ID fixture and then injects duplicate rows directly into the test-owned live package. That exercises the actual readonly first-ID and later mutator admission boundaries without serializing the malformed graph. Public Python offers no corresponding raw-package injection API. A wire duplicate cannot stand in for that post-construction state.

Preserve Native D0's direct inventory and exact inherited setter refusal/atomicity. Change the Python wire-duplicate partner to the existing constructor refusal, with explicit constructor-stage evidence and immutable input/unrelated valid receiver preservation where observable. Existing binding rdocx_to_pyerr at lib.rs117 maps Error::Opc to PackageError. The source-derived message is OPC package error: invalid relationship XML, from rdocx error.rs7 and OPC error.rs31. Qualify its actual installed result later, without claiming execution here. No captured owner exists for that failed constructor, so do not retain impossible duplicate setter/held assertions or manufacture a private injection hook.

All unique-ID E0/E1/E2 constructor/held/edit/remove/content-type/save/reopen positives remain required. Reconcile CONTROL-MAP and canonical consumer expectations to the exact distinct entry boundaries before another affected source assessment. Do not admit malformed duplicate packages, weaken the parser, alter error priority or replace the original valid internal70-input installed cohort. This is a source-established test domain defect, not an already executed Python failure or a production regression.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Native and Rustdoc assessment

Native D0 now independently qualifies first-ID read inventory, actual None URL/ID and strict external getter refusal on the live injected duplicate graph. Its setter expects the source-derived old styles duplicate-ID error and compares raw part bytes/Arc identities, complete ordered owner relationships/package relationships, ContentTypes, typed model/opening lineage, identifier/styles/footnotes and optional numbering/comments, checked owner and physical XML. No invalid package serializer supplies its snapshot. This matches the qualified Q1439 direct-state approach.

Unique-ID E0/E1 and both E2 removal epochs preserve their prior graph/content-type/target/held/save/reopen assertions. Explicit controlled stage labels precede fixture and actual setter/removal calls and follow their deciders. The six previously qualified negative setup/predicate/atomic/cache section is unchanged. Public first-ID editor omission remains masked, with no false kill or bypass. Q1442's Rustdoc correction accurately limits in-place eligibility to the first eligible unshared External relationship, names Internal fresh-edge preservation and retains mandatory malformed-table preflight. The prior stale comment finding is corrected.

## Exact authentication and readiness

All30 manifest members authenticate, including HANDOVER169cb42ef94ff347566a9b6d04c4bbe5360ce3750a7a4bd1fc6bd22af7d6eba1. Independently reconstructed all eight forward/inverse diffs match their complete expected images. Removing only the new Native test function from before/after reconstructs the exact RUSTDOC-ONLY images, proving production changes are comment-only. All7188 actual worker hashes and355/24/30 maps match frozen Nativea602a383 and Python42af77b7. Field3f1/template834 and prior caller/strict carriers remain exact.

Prior full implementation/contract and six-negative runtime observations retain their own scope. This successor has no compilation or body result. D1 requires normal remediation and different affected assessment before actual fresh Native/installed execution. All directed controls, original strict6/3, meaningful sensitivities/restoration, scoped/full microscope/LOCAL/provider and final gates remain pending.

Only this review file was written for this source assessment. No source, packet, worker, canonical record, package, target, UI or runtime was changed or executed. END source assessment.
