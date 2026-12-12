# F-X405, corrective shared Body provider, all aspects, pass 7

Reviewed the S96.2 working diff against c4b0a4262, with 16089 insertions and 3408 deletions in 28 product and HLD files. This pass covers the shared Body provider used by F-X362 and the remediation from pass 6.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Pass 6 D2 is closed

The cached-block debug reference at `crates/rdocx/src/document.rs:38633` calls the same contextual whole-document serializer as the no-record fallback at `crates/rdocx/src/document.rs:38658`. An ordinary reference failure still skips the optional comparison. A Body refusal survives that branch and propagates before returning the cached spans at `crates/rdocx/src/document.rs:38651`. The existing byte comparisons retain their foreign-prefix exception and use the actual record's child ranges.

The new regression at `crates/rdocx/src/document.rs:91034` obtains a real writer record containing a raw w14 attribute. The original account is healthy with zero namespace bytes remaining. The test requires the reference write to refuse and leave the account sticky. A fresh funded retry must match the ordinary cached span tuple. This distinguishes the previous independent reference writer. This pass inspected the test source. Execution of this newly added case was pending when the report was written.

## Other aspects and evidence

- **Correctness and contract.** The Native render moves its original work into the operation at `crates/rdocx/src/template.rs:3356`. Scoped inventory obtains the corresponding handle at `crates/rdocx/src/document.rs:62408`. Repeated companion wrappers and note discovery continue on that account at `crates/rdocx/src/field.rs:13589` and `crates/rdocx/src/field.rs:14022`. Unchanged and changed render completion both check the owner at `crates/rdocx/src/template.rs:3927` and `crates/rdocx/src/template.rs:3936`.
- **OOXML, panics and structure.** The span fix retains the existing public serialization role, child order, raw bytes, range validation and conditional comparison. Both branches use the same lower span writer. No additional finding.
- **Tests.** Prior recorded qualification passed 107 Native and 1591 lower tests. The preceding scoped all-target lint completed and the hash harness matched all 49 entries. Those results predate the final debug-reference test. The reviewed diff passes `git diff --check`.
- **Hygiene.** The previous one-shot setter script and generated samples directory are absent. Untracked working-tree entries are the corrective review reports. Retained recovery and qualification evidence still supports the open integration gate. No hygiene finding.
