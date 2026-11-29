# F-X380, Q1425 Native OLD and FIXED frontier, pass 1

**Reviewed**: Independent actual runtime/cause assessment of old-native1 manifest680a2adc1fba88bb5097a8b2391636d7c50d667d4725655403279ea2a44e146c and fixed-native1 manifest5ccea93c04ece481c423271c1a42b9404c85a43af42f87de4a3ec2efcbafcf8d. Scope includes exact production inverse/restoration, copied artifacts, actual catalogue/body chains, deciding source and malformed-negative setup. No new execution is performed.
**Verdict**: 1 test setup defect, 0 demonstrated product defects, 0 smells, 0 nitpicks

## Defects

### D1, malformed negative snapshot invokes an earlier refusing package writer

`.claude/scratch/F-X380-Q1436-metadata3-20261129/document.rs.after:105794`
`.claude/scratch/F-X380-Q1436-metadata3-20261129/document.rs.after:106218`
`.claude/scratch/F-X380-Q1425-fixed-native1-20261129/BODY-1.stderr:678`

The test-local error helper snapshots the negative receiver through fx311_package_bytes before its intended story_links refusal predicate. That shared helper serializes the entire OPC package and unwraps its Result. Intentional malformed relationships can be refused by the writer itself. The actual FIXED body exits101 at that serializer with InvalidRelationship, so it has not qualified the intended negative result at this frontier. This is the existing Q1439 test setup finding, not evidence that the new inventory validator returned the wrong error.

Replace only these malformed-negative before/after serialization snapshots with direct immediate state observations that require no valid OPC serialization. Preserve exact expected story_links errors, cache rejection checks, malformed relationship contents and all positive/edit/content-type/byte controls. Emit controlled case and reached-stage labels before negative setup/snapshot/predicate and after its deciding assertions, so the actual failing iteration is observable rather than inferred. No case label was emitted here, so this review does not assign the failure to a guessed iteration.

A strong available snapshot compares all raw part bytes plus their held Arc identities, exact owner-keyed ordered relationship.items vectors including malformed modes/duplicates, package_rels.items, the complete ContentTypes mapping and relevant typed model/identifier/held owner state. Capture the current checked story owner independently where the case permits it, without serializing or repairing the invalid graph. Existing types expose these parts and Relationship has PartialEq. Relationships as a whole does not implement PartialEq, so project each actual items vector and retain exact owner-map membership rather than proposing an unavailable direct equality. Main model and identifier Arc checks can preserve the existing immediate-owner authority promises. Scope claims to the state actually observed, without inventing inaccessible cache identity or Source authority.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Actual OLD result

The OLD image9457a112 is the exact reviewed production inverse of FIXED254ded3b and retains the identical new Native control body. Only that document production image differs between the7188 OLD and FIXED maps. Existing symbols are present, so no missing-symbol compilation is offered as RED.

Actual OLD LIB exits0 and emits the matching fresh=false libtest artifact with successful build-finished. Copied executable8d5d3562 is226291608 bytes and authenticates. Its exact positive catalogue completes0 before BODY. Actual BODY exits101 at old-policy document.rs:105779 when the first valid Internal story_links assertion receives Other with the former not-external message for rId1. This reaches the genuine old inventory-domain refusal after admitted fixture setup and is bounded semantic RED. Later OLD controls are unvisited. It is not18 measured OLD outcomes or an editor sensitivity kill.

## Actual FIXED result and restoration

FIXED executable1217556714a7cc823dafe4308bbf791fccf4cce55480ce90215256fb3abec4b9 is226293704 bytes, from its actual successful fresh=false compiler artifact/build-finished. It was compiled and copied before the controlled OLD campaign. After OLD BODY101, exact production restoration is recorded before the FIXED positive catalogue and body. Reusing this already copied exact FIXED artifact is correctly distinguished from recompiling it after restoration.

The FIXED catalogue actually completes0 with the sole exact test before its body. Actual FIXED BODY101 reaches the package snapshot setup defect above, rather than the initial Internal inventory unwrap. The linear positive prefix is reached, but no complete eighteen-control success is claimed. The exact malformed iteration is not attributable from these logs, its intended predicate has not run at the failing call, and all subsequent negative/edit tails remain unqualified. No automatic production repair or weakened expected refusal follows this setup failure.

## Artifact and source authentication

Every16 OLD and17 FIXED manifest member matches actual sizes/hashes, including both copied executables, compiler JSON, catalogue/body streams and source images. OLD HANDOVER1e566b35 and FIXED HANDOVER8c3d113e authenticate. Independent full-image comparison reconstructs the exact sealed production inverse from FIXED254ded3b to OLD9457a112. Source restoration leaves actual document254ded3b and Python7cc197fa, with all7188 current files matching FIXED and the355/24/30 maps exact projections. The failed body does not hide another source change.

## Required next qualification

After normal D1 remediation and different affected source assessment, obtain a fresh identified artifact, completed positive catalogue and actual control body. Retain the genuine earlier OLD finding at its exact epoch while separately qualifying any newly affected assertions. Finish the intended negatives and shared/unshared/duplicate edit/remove/content-type controls with useful reached labels and honest unvisited tails. Actual installed strict6/3, meaningful sensitivities/restoration, scoped checks, full working microscope, LOCAL/provider and all final sprint gates remain pending.

Only this review file was written. No source, canonical record, package, target, runtime or UI was changed or executed. END.
