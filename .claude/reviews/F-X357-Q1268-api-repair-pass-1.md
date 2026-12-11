# F-X357 Q1268 API repair, pass 1

**Reviewed:** Source-only successor `.claude/scratch/F-X357-Q1268-api-fix1-20261128` in worker357. Manifest `ad5f4626016882b2d11217ab0c0158b5bfebee59a24857d97437f5d9af6f0fa3`, all seven members authenticated. Full styles after-image `061fee99a5c8d84e37b3878cc0b9e76c487f9f214b7b171041a16cc8953f5351`. Citations below refer to that immutable `styles.rs.after` unless stated otherwise.

**Verdict:** 0 defects, 0 smells, 0 nitpicks in the affected source. Q1268 source correction is supported. No fixed compilation or runtime result is claimed.

## Public classification and strict boundaries

The repair implements the distinction required by the governing plan at `.claude/plans/F-X357-design.md:69` and the ended contract assessment `F-X357-preB1-alternate-contract-pass-1.md`. The actual Native29 eight unsupported-Some Result failures remain the old epoch, not a fixed result.

`styles.rs.after:340` still checks genuine pending failure before parsing either input. None invokes the original strict wrapper at line 344. Some first parses the actual original root through the strict parser at line 347, then classifies only the supplied selected opening at line 349. Missing or Empty selected root and non-IO selected XML parse failure decline at lines 887 and 891. The explicit selected-root shape test at line 894 compares QName and exact bytes before and after the opening, using the checked actual parsed coordinates at lines 850 and 854. A changed body, prolog or suffix therefore cannot enter the qualified route. No output normalization or replacement buffer is introduced.

The syntax conversion is confined to the optional selected-root parse. Quick-XML IO is explicitly propagated at line 888. All other error kinds propagate at line 892. Neither the original-root parse nor the per-unit qualification is wrapped in an eligibility catch. Coordinates, metadata, internal attempted-unit phase and mandatory-reader IO remain fallible. The original and direct strict wrapper still turns missing/Empty roots into Phase at line 865 and explicitly rejects a distinct wrong supplied view at line 914.

For an eligible Some, the two actual owned root-openings move into the shared qualifier at line 353. There is no second opening read, whole-buffer clone, model read or body comparison in that core. Independent byte comparison confirmed the entire qualification core from creation of `original_context` through its final Result is exact to the before-image. Attempted-unit rejection, checked range rebasing, actual source/context/model/physical-owner qualification and error propagation remain unchanged at lines 951, 956 and 977. Selected namespace ineligibility remains the existing subtree semantic refusal, rather than a new general error catch.

The supplied owned Vec is still returned directly through `publication.unwrap_or(xml)` at line 365. Public signatures and B1-off empty omission behavior are unchanged. The Native caller and its existing outer Result handling are outside this patch. The preserved consumer first performs actual root replay, then consumes the plan, as recorded in the immutable full-field freeze `crates/rdocx/src/document.rs:34282` and `document.rs:34286`. No new Native error translation was introduced.

## Applicability and remaining evidence

The entire tests module is byte-exact to the source before-image, independently compared. The actual strict qualification core is also byte-exact. Prior source proofs for mandatory reader ownership, complete model correspondence, real publication roles and generation/parent/range constraints remain applicable outside this public classifier. No new Source credit, reader role, quota, observer, generic framework or public API was added. The tuple alias carries actual parser data used by both concrete entry paths.

This packet is uncompiled. It earns no fixed public52/internal4 result, actual IO result or positive unit qualification. The old Q1269 rank-255 fixture remains unchanged and unqualified, as established separately by `F-X357-preB1-unit-fixture-pass-1.md`. Its coherent fixture correction and actual combined batch remain necessary. B1 omission, full feature microscope, mutation, scoped and final gates remain pending.

Only this report was written. No source, plan, scratch, runtime, target or compiler operation occurred.

END. Review-only lease released.
