# F355 transitive owner contract pass 2

Independent affected review of Q797 actual class-output receiver remediation. No remediation was performed.

Defects: 0.

Smells: 0.

Nitpicks: 0.

Pass1 D1 is addressed at its actual ownership boundary. The proposed substantive private class_bytes_in now returns Result<(Vec<u8>, Document)>, moving its actual already-owned candidate alongside the produced bytes. The old source constructs that candidate at29965 and retains it while writing and validating bytes. The corrected return preserves that same owner rather than attempting to reconstruct it from Weak tuples or scalar state after it has dropped.

Both public class roots retain their existing returns and the one candidate/byte-production algorithm. The byte root can validate or retire against its received candidate after its full old byte/validation work. The file root keeps the same received candidate through write_atomic_file and performs new candidate validation/acceptance only after that old file Result succeeds. An old core/file Err still wins, normal ownership cleanup remains, and external same-chain data is not reset. No second candidate clone, writer, model comparison snapshot or live original-self installation is introduced.

The unchanged-return wording now explicitly excludes the amended private core while retaining all public and eight seed-wrapper return contracts. The signature matrix and both caller sketches agree. The sketches are correctly labeled prospective and incomplete for exact metadata selection. Their comments do not claim an implemented installer or waive actual required-proof/refusal outcomes.

The remaining read/reopen-row successor binding, original versus candidate projection separation, actual producer/installer implementation, arbitrary publication error ownership, complete transitive caller/cfg/binding union and final current-group validation remain open. This affected pass does not reinterpret those inherited gates or claim a compiler, source-ready or whole F355 result.

## Authentication and scope

Read HND, full before/corrected proposals and signatures, all four exact edit records, all four complete forward/inverse diffs, protection and read account, the five direct pins, original static record and caller classification, and the ended pass1 report. The supplied class-root export D-29963-30001.txt is the direct defining source evidence. Its existing entry checks were not analyzed as resource-boundary work. No additional callee or source graph was followed.

Authenticated the13-member correction against manifest570ecbdbd81a6343fb4078e7e90b9cd429aff92b2d05bbc3c4eebf1d8b1ec98c, all73 original members and all five direct pins. Independently reproduced both beforeimage matches, every literal offset and intermediate whole-file hash, full forward/inverse recovery, all four exact unified diffs, and parsed equality of the signature matrix outside class_byte_core. Reauthenticated ordinary inputs after reproduction. The128-row caller record retains25 production/cfg-debug,7 Parsed matches and96 literal tests. That preservation is not a new semantic audit or complete global source census.

An initial inline verification expression had a Python syntax typo before execution. The corrected read-only verifier completed all equations. No packet or source was changed by either invocation, and this is not a product gate result.

Only this report was written. No product/scratch/shared/status changes, compiler/tests/runtime, actual or held trees, targets/artifacts/executables, process/controller/helper/C++ access, or stopped resource-limit/funding investigation occurred.

Bounded disposition: Q797 class-receiver correction is clean for Root adoption. Original73 and ended pass1 remain unchanged. All actual implementation and later acceptance gates remain pending. END.
