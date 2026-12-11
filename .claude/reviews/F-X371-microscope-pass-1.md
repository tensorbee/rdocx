# F-X371, microscope, pass 1

**Reviewed**: complete frozen working diff against worker Base/HEAD `77128f0b155f37ad34f0dd9462bad744909b70b3`, branch `work/f-x371-codex`. Five files, 778 additions and 21 deletions. Canonical review prefix `b5abb1a4ebdef8a702958b88781931c4edd6264f`.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Independence and exact inputs

I did not author F371 production, tests or HLD changes. My earlier contribution was its independent design contract audit. My earlier work on unchanged providers is not independently reapproved here. This pass audits the F371 incremental implementation and consumes applicable authenticated provider observations only.

Authenticated `/private/tmp/s961-f371-micro-input1/INPUTS.json`, SHA-256 `977c45cfe915d17f19447071131da69817d1e5e8219168d1612ecda56b0847a7`. All 5,089 sealed paths matched before substantive review and again immediately before writing this report, including all 5,061 worker tracked inputs and pinned canonical ignored run state. The worker has exactly the five declared dirty paths. Approved plan is `9289aec9717c4538d9a0614764ab37722710d3d955f7202b8e15fd17c6829164`.

Current Native source is `6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87`. Regression source is `4cf93e2bbce4829efc77698106565b8aea47b28d34f3ab729738b6c9f9590978`. HLD04/10/12 changes are exactly the listed contract impact. No lower, Field, Template, configuration, public API or baseline change is present.

Independently checked every member's size and SHA-256 in Base2, fixed1, mutants1 and strict4: respectively 465, 456, 672 and 423 members, with zero mismatches. Their manifest hashes are `655991c9df508de88afb6e6720d3e7a030e1487b4615e3b30acfc0e775fbf047`, `0cab44cf7c2973db6255cd0a8318f113319fbc9a530623ec0e2bc8bf279a356c`, `52725d60ead3cd54579ec17c0af9ec3d0ad0517d8dcb62b2b1d8f9699cc8d143` and `7d496906be0da2eb0bbc4e4829c4651f049e631711770bd5feee672ba7b87235`. No Cargo, executable replay, process mutation or target access was performed by this review.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Six aspects and contract closure

| Aspect | Examination and result |
|---|---|
| Correctness | `crates/rdocx/src/document.rs:28030` retains original physical selection, non-TOC occupancy and checked allocation. The tail at `:28086` constructs a numeric map from locally generated decimal strings. Each image reads its own original role, maps once and preserves unmapped members. All candidates precede the conditional single COW assignment at `:28105`. Cycles, chains, zero, sparse, absent/subset and stale membership have independently enumerated literal expectations. No finding. |
| Contract | Both existing writer branches at `crates/rdocx/src/document.rs:28072` succeed before role assignment. General authored IDs, names and repeated registries are untouched. Actual prepare callers at `:31187` retain ordinary/scoped dispatch, preflight and later flush ordering. The public staged output and conditional normalization/install policy at `:30972` and `:30997` remain unchanged. A1-A12 local versus integrated/final obligations remain separated. No finding. |
| Panics | Numeric `expect` inputs originate solely from i32-to-string entries created in the same function. Checked max-ID exhaustion still precedes both writers. Added set/map allocations are ordinary allocations explicitly disclosed by the approved resource contract, with no invented OOM/refusal promise. Test fixture indexing and unwraps follow asserted constructor premises. No new untrusted-input indexing or unchecked arithmetic is introduced. No finding. |
| OOXML | No serializer, namespace, child order or accepted XML grammar changes. The existing patch and reparse paths remain intact. The public sequence compares complete first/second main XML and qualified bookmark markers, while the scoped test follows real source preparation, namespace closure, text extraction and paid copy. Existing marked-source and TOC reuse controls remain applicable. No finding. |
| Tests | Reviewed actual fixture literals, independent role sets, public reverse-TOC input and assertions rather than aggregate totals. Base assertions discriminate the changed policy, ten mutations are meaningful compiled semantic failures, exact restoration and rebuilt positives exist. Final type-alias adaptation is exactly reversible and does not alter assertions or literals. No finding. |
| Structure | Production adds one concrete numeric map and one local closure with three real set consumers. No new public method, wrapper, module, trait, generic parameter or persistent metadata. New helpers are confined to the existing test entrypoints. Three HLD edits describe current intent and no broader authority. No finding. |

Paths in this table refer to the frozen worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x371-codex`.

## Acceptance and semantic evidence

- A1/A5: `crates/rdocx/tests/regression_test.rs:424769` and `:424964` use real ordinary headings and two reverse-request TOCs. Current Base admits 2 entries, 2 bookmarks and 0 diagnostics, completes first save, then genuinely refuses the unchanged live repeat. Fixed and final strict4 runs reach repeat 2/0/0, second save, complete main XML/marker/entry/saved-inventory comparisons. Separate reopen/edit/held assertions reach 3/1/0 after actual paragraph insertion. The O1 distinction between first-save live numeric IDs and committed normalized IDs is explicit, not an observed-output repin or hidden reopen in A1.
- A2-A4/A9: `crates/rdocx/src/document.rs:111959` enumerates eight role rows independently of the mapper and asserts actual allocated model markers first. Expected examples include preserved subset `{2}` becoming `{1}` in the two-cycle, `{3,0}` becoming `{2,0}` in the chain, empty remaining empty and stale77 surviving. Complete unrelated registry fields and held original model/registry are compared. `:112106` proves empty/identity and equal-image Arc preservation, including changed physical marker order with unchanged set images.
- A6-A8: `crates/rdocx/src/document.rs:112180` exercises actual TemplateMainWriter patch, reader_source continuation and checked extraction of `A&B0` before literal role comparison. `:112151` proves exact max-ID first error with unchanged identifiers/model/main-part bytes and held model. `:112243` keeps text-copy refusal separate. `:112265` obtains a real generated-Field reader/repeat Word refusal before canonicalization and then asserts the same first error, no role publication and no reader_source installation. This does not infer one ledger from another.
- Applicable existing controls include Source7 at `crates/rdocx/src/document.rs:109889` through `:110266`, actual TOC reader-facts continuation at `:107984`, no-op body-slot sharing, lazy final-ID allocation, public reservation refusal, repeatable whole-paragraph bookmark reuse and marked-source physical-offset preservation. These establish their actual asserted boundaries, not universal package/receiver or native Word parity.
- A10: inspected all ten owned mutant diffs, artifact records, named runtime assertions and output logs. M1 restores the old sequential update. M2 promotes absent preserved membership. M3-M5 omit individual roles. M6 reverses the map, M7 cascades and M8 drops unmapped members. All reach the literal role-image assertion after compiler0. M9 moves publication before the actual failed writer and reaches `failed patch must not publish roles`. M10 always detaches and reaches the equal-image COW assertion. They are distinct kills. M1's initial archive-mode child-creation failure earns no kill, its same-artifact runtime2 supplies the actual membership0/assertion101 receipt.
- A11/A12: all six strict4 scoped gates have actual zero exits. The test-local alias inverse recovers the entire earlier regression source exactly, including every literal/assertion/body. Final regression artifact `f26e8b1d9bf6f1bd0a2651ea6bed01a2b1bcc76cdb3eefb8b08d6bce0d6f6a0b` is compiler `fresh:false` and supplies two fresh public passes. Nineteen other outcomes are consumed through unchanged Native, lower, test-body and dependency boundaries: fifteen Native functions and four existing regression controls. They are not nineteen fresh strict4 executions.

Base2 records 25 waited children with five actual semantic assertion101 and sixteen passing tests. Fixed1 records the same 21 semantic functions passing. The mutation receipt inventory separately accounts for all 54 children, including M1's runtime retry and 24 restored-shipping children. All ten compiler0 and semantic101 results have actual artifacts and distinct receipts. Restored shipping has 21 passes. Strict4 has eleven zero-exit children, including literal audit, six scoped gates, fresh build/list and two public tests. Wrapper exit, compiler success, membership and semantic outcome remain distinct. Process observations support only their recorded PID/session-created PGID/observed UID/start/cwd/wait facts.

Historical Base1 setup failure, strict1 header guard, strict2 supervisor interruption, strict3 test-only type-complexity lint, M1 archive transport failure and historical PI7/078 observations remain separately attributed. None is relabelled product RED, mutation kill or current GREEN. Formatter equivalence is actual byte identity for the prior formatted files and exact final alias expansion plus ordered literal preservation, not an AST equivalence claim.

## Limits and handback

No new runtime was performed by this reviewer. Recorded Rust1.97.1 opt1/debug2 semantic observations with assertions and overflow checks do not establish performance, RSS, Word or broad native parity. No complete-suite or canonical-prefix run is inferred from the worker's local results. Current F372 integration-only test literals are outside the worker's compiled inputs and are not relabelled as fresh canonical evidence.

The approved A12 genuine LOCAL provider exception remains conditional on actual reviewed integration, authenticated applicability and any earned focused canonical reconciliation. This report does not mark that checkpoint completed or clear shared status. Prepare, integration and all final Native/Source/resource/Word/schema/Python/CLI/WASM/binding, samples/hash49, CI, three-host SemVer, F286NativeAll/PythonAll/RSS/timing, full verification, sprint review and delivery obligations remain pending. F359 retains its own fragment/property/geometry/known67 requirements.

Only this review file was written. The review pass ends here and all review ownership is returned. No remediation, approval, prepare or Source continuation is authorized by this report.
