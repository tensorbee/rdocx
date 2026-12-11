# F-X383 contract review, pass 1

## Verdict

0 defects, 0 smells, 0 nitpicks in the assessed draft. The proposed repair is bounded to the selected text-leaf shape gate and preserves existing checked decoding, source authority and publication policy. This review does not approve the plan, authorize implementation or establish an executed failure/pass.

The exact assessed sole draft is `.claude/plans/F-X383-design.md`, SHA-256 `be5d699276b3350e392b8048a6202a6e572213132c0aceff7fc6749aeac611ea`. The reviewer authored neither this plan nor the GitHub intake ENTITY direction. The earlier intake-author reviewer was withdrawn without a report and is not represented as an independent clean pass here.

Repository guidance/workflow, canonical design and closure requirements, Q135/HLD story, intake HANDOVER/addendum/C08/B12 and verified donor source, actual helper and both publishers, checked scalar decoder/lexical validator, public wrappers/options and cited source/namespace/destination contracts were read. Current canonical HEAD is843b42b245725a8aa80137033e085f52c5554929. F383 remains pending and unclaimed in CURRENT_SPRINT and BACKLOG, and the plan remains draft. Its earlier capture-HEAD wording is preparation history, not a current clean-tree claim.

CP47's hold was respected throughout analysis. No report write was queued before Root explicitly released the freeze following actual copy3577 and independent authentication35384. Only this canonical report was then written. No Source, plan, status, progress, other report or evidence changed. No import, Cargo, compiler, formatter, test/runtime, process/target probe, cleanup, Git mutation or network action occurred. Held worktrees were not accessed.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Mechanism and checked text contract

The source-supported defect is concrete. `crates/rdocx/src/comparison.rs:14041` first calls source_content_model, then its shape loop admits only the first depth-one Text event at :14075. The current checked model can already contain decoded reference values, while the later loop refuses GeneralRef. The plan at `.claude/plans/F-X383-design.md:26` changes only that shape arm to ordered depth-one Text/GeneralRef and removes its counter. No decoder, public API, new file/module, descendant collector or Source read is proposed.

The existing model boundary remains authoritative. source_content_envelope at `crates/rdocx/src/comparison.rs:13992` supplies the actual qualified run context, then source_content_model at :14020 requires one typed content model. `crates/rdocx-oxml/src/text.rs:10263` performs original Word input admission and checked owner validation before construction. Checked lexical validation begins at text.rs:41. `crates/oxml-core/src/xml.rs:398` validates numeric references against XML1.0 character ranges and recognizes only the five predefined names. Unknown names and illegal numeric characters cannot acquire admission merely because the later shape loop accepts GeneralRef.

The selected decoder at `crates/rdocx-oxml/src/text.rs:9346` and its Text/DeletedText uses at :10389 and :10420 remain unchanged. The permissive fallback in `crates/oxml-core/src/xml_text.rs:21` belongs to unrelated/general consumers and is explicitly excluded from repair. The broader CDATA-capable element collector at xml_text.rs:65 is not substituted. This preserves the separation between validated input, decoded scalar value and selected-leaf shape.

Existing scalar range checking at `crates/rdocx/src/comparison.rs:14083` precedes chars-based selection. The plan at :30 correctly uses Unicode scalars, including one scalar for an astral character, rather than reference spelling bytes or UTF-16 units. Equivalent legal spellings, empty/full/interior cuts and reference-only leaves are discriminators. A valid reference leaf with invalid bounds newly reaches the existing range error after its newly admitted shape. That intentional boundary change is explicit, while checked lexical errors and opaque-shape refusals retain their earlier precedence.

The original element opening/name and xml:space rewrite remain at `crates/rdocx/src/comparison.rs:14097`. Output escapes the selected decoded value once at :14147. The plan distinguishes normalized payload spelling from exact retained shell bytes, and explicitly limits opening-byte equality when existing edge-whitespace handling rewrites attributes. CDATA, comments, PI, nested children and other opaque events remain refused only when this selected helper path reaches them. No new global opaque-input rejection is promised.

## Both publishers, physical ownership and effects

The plan names both actual helper consumers. Publication capture at `crates/rdocx/src/comparison.rs:13519` derives the selected source fragment using supplied context and scalar selection, then independently compares selected and emitted typed models. It records owner, ordinal, range, original source/context and physical provenance. Preserved-run publication at :14231 selects the actual typed source slot and applies the same helper before its existing source/namespace/model consistency checks. Neither path may replace physical selection with equal bytes or equal decoded text.

run_publication_roles at `crates/rdocx/src/comparison.rs:13838` retains complete typed/raw selection, boundary and occurrence guards. Resolved occurrence restoration at :13558 groups actual owner/ordinal and rejects overlapping physical provenance, changed source/context/action facts, altered emitted scalar payloads and incompatible shells. The design's A383-5 at `.claude/plans/F-X383-design.md:95` requires both real publication paths with equal-text wrong-owner, repeated occurrence, alias/rebound-context and wrong ordinal/role/range controls. A helper-only success cannot discharge that row.

The narrow shape change leaves checked parsing, resource/Field reads, candidate preparation, destination proofs and publication order in place. These effects are explicitly retained at `.claude/plans/F-X383-design.md:34` and in A383-4. Simultaneous lexical/shape/range faults and actual public atomicity are named tests. No equality certificate, cached model, decoder shortcut or suppressed mandatory read is introduced. HLD04's source/Field/resource authority remains applicable independently of text equality.

## Public modes, owners and destinations

`crates/rdocx/src/comparison.rs:1128` preserves compare's default delegation. compare_with_options at :1138 validates timestamp/options before constructing comparison inputs. ComparisonOptions at :680 retains Run default, explicit Word/Character modes, four false ignore flags and an empty ignored-story vector. The draft gives exact signatures/defaults, explicit None behavior for Python ignored stories and unchanged invalid/duplicate-story boundaries. It neither compacts Character output nor reopens completed F291.

The actual Python route at `crates/rdocx-py/src/document.rs:15255` constructs existing options, stages the Native operation and conditionally prepares/commits Conservative publication before installing the candidate. Its diagnostic tuple is not a revision count. CLI compare at `crates/rdocx-cli/src/commands.rs:1995` opens both inputs, calls Native, measures actual story revisions and publishes only after success. Existing flags/default Run are present at main.rs:310. The plan requires installed/public tests and actual output artifacts, not private helper or diagnostics-only substitutes.

A383-6 at `.claude/plans/F-X383-design.md:96` requires both public resolutions on separate copies, literal original/edited destinations, protected metadata/relationships, save/reopen and supported held/fresh observations. Native accept_all/reject_all remain callable at `crates/rdocx/src/revision.rs:507` and :512, with existing Python/CLI routes. Second compare must show zero actual story revisions rather than an empty diagnostic return. Public defaults/options and no-op behavior remain controls.

The bounded schedule at `.claude/plans/F-X383-design.md:113` explicitly covers body, header, footer, footnote, endnote, comment and body text-box owners in Native, with unchanged per-owner sentinel and part/relationship/occurrence witnesses. Word plus both destinations covers related owners, while body/header also carry Character and installed/CLI evidence. This is a justified risk matrix rather than every mode-owner permutation. An unsupported current fixture must preserve its actual failure and return to INT before acceptance, not silently broaden admission or drop its promised owner.

## Intake closure and evidence limits

Q135's HLD story at `docs/hld/14-development-backlog.md:10364` and intake C08/B12 remain mapped separately from other Issue453 families. The actual Issue453 side observation at `.claude/scratch/S96.1-github-intake-20261117-1/issue-453-body.md:123` names the reference refusal. The donor regression at PR450/verified-head/crates/rdocx/tests/regression_test.rs:413188 uses the body/header complex reference string and Word/Character. Its literal Word expectation at :413228 is deletion ampersand, insertion plus, deletion now and insertion later. Those donor outcomes remain unverified current-source claims, not local acceptance.

A383-2 provides a small independently admitted public old/fixed discriminator, while A383-3 retains the complex donor and related-owner requirements. The original unavailable Issue453 pair remains evidence debt rather than a fabricated artifact or scope reduction. Fixture/compiler/open failures cannot count as semantic RED. Both current actual publishers and the actual shape assertion must be reached before the bounded repair receives old/fixed credit.

The regression gate, existing test carriers, built semantic mutants, source restoration, installed wrappers, scoped checks and repeated independent microscope are explicit at `.claude/plans/F-X383-design.md:125`. HLD impact is a concrete three-file intent list. Parser/preservation, compatibility, shared-consumer and binding risk riders retain the full integrated source/Field/resource/schema/Word and other original acceptance obligations. Immutable49hash entries and seven samples cannot be rerecorded. Internal destination agreement supplies no external oracle claim.

## Handback

INT may disposition this independent contract pass against the exact draft. The draft itself remains unapproved and unclaimed. Implementation still needs normal approval/claim/start, current pins and source coordination, admitted old-source semantic RED, actual fixed public/source/destination proofs, meaningful compiled mutants, scoped/HLD/microscope/preparation/integration and all original final gates. Review ends and control returns to INT.
