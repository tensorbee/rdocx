# F-X380, full working review, pass 2

**Reviewed**: The complete four-file working diff against worker Base/HEAD278c32c5 on work/f-x380-codex,9411 inserted and173 deleted lines. Canonical Root plan through Q1460 and current Root HLD03/04/10/12/14 are the contract. Both sprint records mark F-X380 in-progress. This is independent review, with no implementation or test execution.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D1, shared numeric lookup also changes old-P note and comment publication outside the adopted compatibility exception

`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x380-codex/crates/rdocx/src/field.rs:11700`

The numeric-alias fallback in word_value_edits applies for every numId consumer, including calls with no suffix slot collection. For an admitted qualified numId value07 and a nonidentity map7-to1, the previous exact string lookup supplied no edit, while the new numeric fallback supplies replacement1. This is correct numeric linkage as a potential additional behavior correction, but it is not confined to the adopted selected H/F suffix domain.

The existing old-P note path calls that helper at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x380-codex/crates/rdocx/src/field.rs:7532`, then directly publishes the resulting note.xml at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x380-codex/crates/rdocx/src/field.rs:7577`. This happens before the late selected-owner roster and S discovery at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x380-codex/crates/rdocx/src/field.rs:7602`. The later identity/marker operations on that note do not supply a different numId remapping. The imported old-P comment path likewise calls patch_word_values for numbering_values at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x380-codex/crates/rdocx/src/field.rs:7505`, before rereading the resulting comment. Admitted paragraph-property parsing retains both numeric7 and the original07 leaf at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x380-codex/crates/rdocx-oxml/src/paragraph_properties.rs:1809`. Thus this is a concrete successful-input output change in already selected note/comment owners, not merely a different internal map key. It does not depend on any new selected header being found.

Canonical Q1451 requires shared-caller reconciliation and preservation of old-P decisions at `.claude/plans/F-X380-design.md:1250`. The explicit old-output exception in Q1453 at `.claude/plans/F-X380-design.md:1259` covers modeled numbering rStyle at the three named policy callers. It does not adopt this additional old-P numeric publication correction. The new seven-row witness matrix at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x380-codex/crates/rdocx/src/document.rs:68377` covers H/F numeric aliases and three rStyle routes. Its delta-note row concerns rStyle with canonical numeric input, so it does not independently settle this numeric legacy scope.

Root must either adopt the exact additional old-P numeric compatibility change through an independently reviewed amendment, with genuine note/comment noncanonical and canonical/identity partners and actual OLD/FIXED publication evidence, or restrict numeric alias behavior to the approved domain while preserving required S mapping. Preserve allocator IDs/order, old errors, Source authority, raw foreign/style-ID behavior and original fixture/hash baselines. Do not infer approval from the shared helper or from the existing H/F07 results. This finding is source-derived. No new old-P07 note/comment package, execution or observed RED is claimed.

## Smells

0.

## Nitpicks

0.

## Full scope and aspects checked

Read and traced the complete feature implementation across field.rs, document.rs, template.rs and Python test_core.py, including the substantive prefix/suffix importer and actual callers. Checked correctness, contract, panics, OOXML, tests and structure. The four frozen source hashes are document504074bc1064face1aeaf295214dc84992ca57ff40bbd84387584993dc2a16a6, field95bf99779cfea3e103d72c7473bb60dc580e919f142e9a210014d975c7a3d4cf, template834296765de6d9c008f99ba7d63db421a23c8de39bb35224d1e88f3a2e996ca6 and Python7dbef56437332bad8e1aec75af570f68aaefdfbcb671026b333d9ffca5f892a4. Authenticated every actual7188/355/24/30 map entry against the frozen worker. No source writer was active and no worker file was changed by this reviewer.

A1/A2: checked actual selected H/F roster ownership, first-definition style closure, numbering/abstract/override and transitive style edges, original-key P/S separation, preserved completed allocator maps and physical order, comparison projection and noncascading final mapping. Pass1 numeric S and omitted modeled rStyle defects are corrected. Numeric original/current slots preserve physical spans while using numeric identity. The typed rStyle traversal covers both abstract levels and instance overrides, with real S, initial-P and delta callers, while opaque QName lookalikes remain outside it. D1 is the additional shared numeric compatibility scope.

A3/A4: checked completed owner receipts, original-coordinate translation through actual producer batches, frame and value verification, same-byte reuse versus fresh-owner copying, part-local relationships and content types, marker/drawing allocation and independent old-user custody. Checked main, note, comment and secondary H/F reference maps, own-owner precedence, global appended names, incidence closure and final physical publications. Missing transport fails rather than guessing from equal bytes.

A5/A6: checked actual rich records, sections, regions, repeated/legacy/grammar/formatter and Source/Bytes call paths. Actual factory ingress acquires related owners against current package Arcs. Source cache keys use physical part identity and current Arc checks. Changed scoped comments use a genuine current writer, new-frame census/edit, source_comments read and whole-current-comments publication before staged preparation. Some/None, unchanged-owner and empty-suffix paths retain their separate behavior. Additional scans, copies, writer/read operations and attempts remain real work, without invented Source or quota credit. Existing test work observations do not replace final memory/timing qualification.

A7/A8 and the admission amendment: checked qualified namespace/attribute edits, opaque/raw preservation and schema ordering through existing typed publishers, actual old mandatory guard order and candidate atomicity. Traced internal hyperlink inventory through the Native owner snapshots, eager/lazy and cached Python pieces, constructors/publication and captured hyperlink views. The shared private inventory predicate has two substantive users. Actual internal owner/target, mode/type and first-ID rules are consistent, external URL getters remain strict, and mutation still passes mandatory package admission. Native live duplicate-ID reads/atomic edit refusal and Python serialized constructor refusal are distinguished. Unique-ID E0/E1/E2 edit/type/payload/held/save-reopen controls remain. No new public API, target property, module, trait, shipping generic, feature flag or Source policy is introduced.

No additional concrete defect was found in bounds/error handling, raw/schema custody, Source publication, lifecycle handling or structural rules. Existing invariants and actual private producer checks support the new indexing/expect sites. This does not assert that unsupported or unmodeled states have become supported.

## Acceptance evidence and limits

Authenticated all139 members of actual FIXED cohort manifest562a3fd0d57761a56a7ad4e6fb17375c2f62f1fb2c6b326d3099231b2fdc1a82 and all102 members of current PAIR Native manifestbd59e189b13f5ae218d9254bf3999d4a3e297463aa0a643611c638cc0fdeaff4. Reviewed their actual catalogue/body receipts and relevant fixed assertion paths, not just aggregate counts. The earlier OLD2 packet records five admitted public semantic failures, while its private initial-P missing-numbering setup refusal remains distinct. FIXED five separately collected bodies complete helper controls, original24 plus three channels, seven new witnesses/fourteen graph epochs, focused18 and strict6/3. The current PAIR aggregate has actual LIB0/CAT0/BODY0, all seven derivative roles and fourteen graph epochs, with exact28-member manifestd65f7fffad525c369d824435908ffcd6e41164880713f42c43c9e01c1f36f7fe. Original77 archives and strict deterministic outputs remain unchanged.

Inspected fixed graph assertions, qualified owner/reference/definition linkage, independent old blueR versus imported redRMerge1, preserved note specials/payload and opaque raw data, held receiver/donor and saved/reopened checks. The same-input Python derivative uses one selected body paragraph shared with the Native operation and fixes graph expectations before Native/Python equality. This is substantive additional pairing coverage, not relabelled OLD evidence.

The earlier K1-K11 and strict-URL experiments remain source-bound historical observations. Canonical ID fast paths, original P/S seams and the strict inventory predicate retain their relevant control meaning. Those observations are not reruns of new numeric/rStyle cases and do not settle D1. The new fixed witnesses supply their separately stated source-bound coverage.

Installed epoch3 qualifies its earlier exact wheel/source only. Epoch4 protocol d49221c6 is independently clean, but current matching wheel/runtime three-node results were pending when this audit began and are not awarded here. Scoped final-source Clippy/full LOCAL/provider/integration and all original schema/Word/render/hash49/resource/SemVer/full/final riders remain pending. This source review performs no Cargo, pytest, Native, Word, cleanup, source or shared-record action. No withheld gate or missing evidence is silently waived.

END full independent working review.
