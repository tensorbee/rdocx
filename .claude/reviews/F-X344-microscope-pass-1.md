# F-X344 implementation microscope, pass 1

**Reviewer**: Codex agent /root/contract_334, actual nonauthor of the F344 implementation, test additions, reconciliation and mutation campaign authored by contract_360_fresh. I authored F370, which is already canonical in the composition prefix and excluded from this owned incremental diff. Its actual independent review304605e1 is consumed as inherited evidence. Preservation comparisons and existing consumer observations below are not a self-review or a new clean F370 claim.
**Reviewed**: FULL F344 working diff against composition Base/HEAD5f1c82145ab908edfe7724d7eb83722ce4229ba0, work/f-x344-codex. Three files,1377 additions and47 removals. Original claim Base116b688c924f7f6114961320d9efe57944e3cb99 remains the separately authenticated old producer.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

0 found.

## Smells

0 found.

## Nitpicks

0 found.

## Inputs and independent authentication

Read AGENTS/CLAUDE, canonical WORKFLOW/microscope/verify and applicable risk/voice instructions, full approved F344 plan8e13febb including A1-A9, M1-M13, P1-P15,14-space inventory, priority compatibility exception and approved genuine LOCAL gate. Read the actual F368 priority closure, F344 design/composition/triage reviews, F335/F337 current contracts and inherited F370 contract/review. HLD10 is the complete approved implementation impact. Applicable architecture/packaging/parser/testing context is retained in the frozen snapshot.

- INPUTS e21408f34449bab43d4e945c3127bb547b40bb4abb85991e07ca9147bbbd2eae authenticates all39 copied files, zero mismatches.
- Final HANDOVER4e51ddc8489bb05661cc119421a528c2c424c10bd04cb7f93f821bcb1317838e.
- Final MANIFEST0f5368328a2f0c00efb02dc2c789ea9ba58aa430834a6dc5110f37bfc20cb519 authenticates all238 members relative to its EXPLICIT evidence_root /private/tmp/rdocx-s961-f344-codex-evidence, not relative to implementation-final1. Independently checked every size/hash.
- FINAL-TRACKED04a64c7febb65f942ac77505f94eb349c31979d9913dcdcfef2cd20847795b6c independently matches all5048 current worker inputs, zero mismatches.
- Actual git diff is byte-identical to WORKING.patche236af817c9c8b175e0372e8164a5543deca8ef84dfccfbe3ef6b360e0c544de. Only html.rs, regression_test.rs and HLD10 differ from5f1.
- Final importerc38ac70db561887f715e631abd9267725e807953a461bd688bf971e0e20e759a, regressionfd09eddf62e2a851c66ad54ff8d270936e3e4bbf025d8b39bfe3e0f845c3acb7, HLDbc7c23940aae47ddd31902547a95a69b89b7af62aa213656e3fd44a69687a13b. Inherited writer9cbd2e4e and49baselinea15fbb00 remain exact.

The normal fast-forward, original claim preservation and complete bidirectional regression/HLD reconciliation were independently checked in composition passes1/2. D1's two new cleanup callers now remove only their owned files and use nonrecursive remove_dir. N1's A12 comment matches the second-bold/zero-drop assertions. Those closures remain applicable. Neither backup history nor old partial failures is replaced by the new composition identity.

## Correctness, grammar, containers and panics

Source citations below refer to the frozen files under /private/tmp/s961-f344-micro-input1. At html.rs:575-586 only the six byte-identical InlineHtml spellings map to strong/emphasis/strike. Html block events, case/attribute/space aliases, comments and unmatched forms remain raw events for diagnosis, never a generic passthrough. Code and escaped forms remain ordinary parser text/code. Start/End conversion uses the existing markup emitter, so malformed raw-tag input cannot be delegated to HTML5 recovery as a successful pair.

The full project_markdown flow at html.rs:621-781 retains original byte/event/depth/text guards. Its real-parser parents use monotonically unique admitted event ordinals, not numeric depth alone. Openings record the actual parent, segment index and mark. Only matching stack top in that same parent converts. A mismatch leaves the other live opening intact. Real container exit retires only openings belonging to that parent. A pair around complete delimiter children is valid, while crossing a delimiter/link/paragraph parent is not. The sibling and crossed controls distinguish these cases.

I traced the segment/index invariant: indices are created from the current segment length, the event is appended before future use, and the segment is drained only when openings is empty. No live index survives a drain. Both new expects follow explicit successful last/pop checks. Parent IDs are bounded by the checked event count. No untrusted unchecked slicing, UTF8 conversion or arithmetic is introduced by the pairing code. Original image nesting bookkeeping remains tied to the original balanced parser events and original depth bound. No new module, trait, generic, public option, dependency or forwarding abstraction is introduced.

## Error order, resource domains and original offsets

At html.rs:640-681 event-count guard precedes the original depth or retained-text guard. A failing event contributes no source-element entry or diagnostic and requests no suffix event. Until a supported opener is live, unsupported HTML and unmatched closers keep their original immediate diagnostic behavior. The new buffer is limited by the existing admitted original-event bound, with each event in at most one unresolved segment. Flush scans/drains each admitted segment once. This does not claim tighter control of pulldown's internal preprocessing, universal runtime or allocation-failure timing.

At html.rs:606-618 and :682-760, an original scan failure replays only earlier definite drops. Completed pairs are no longer raw drops. Still-live openings at a hard cut remain unresolved and do not supply guessed diagnostics. Natural End/EOF retires unmatched openings, which can then count as definite drops. Cumulative diagnostics preserve original event order. Earlier definite diagnostic exhaustion can beat the saved original scan error. The explicit accepted exception for a live opener at a cut is retained, rather than falsely promising old priority for every eventually unmatched input.

Unchanged Limits at html.rs:136-166 retain64MiB input/retained bytes,100000original events,256original depth and10000diagnostics. Converted events grant no exemption. MarkdownHtmlBuffer:548-561 still bounds actual escaped output before growth. Existing DOM node/depth/retained limits at:1850-1885 apply to newly admitted markup, so raw-tag depth is not made free. Actual near252 at DOMdepth256, over253 refusal and deep300 refusal are retained evidence, not a guessed tag-depth equation.

Original UTF8 ranges remain attached to raw events through conversion/drop. Source-element link/image ordering is original-parser bookkeeping. Existing public merge at html.rs:1001-1053 maps actual HTML element diagnostics back to those ranges, checks combined count with checked arithmetic and performs stable source-order sorting. New emphasis nodes do not introduce source elements. The multibyte prefix and unresolved-image assertions protect distinct raw versus resource offsets. No UTF16 or normalized-string offset is substituted.

## Public callers, template atomicity and preserved XML

All four existing Native routes reach the shared projector: direct/options at html.rs:996-1006, bounded file at:1057-1064, and local-image file through:988 and open_local_import. The local-image route still projects before DOM/resource discovery and then uses the normal options import. Existing relative-path, traversal/symlink and bounded-byte checks remain unchanged. Direct HTML import is unchanged. No Python/CLI signature or WASM import surface is added.

Options import still performs existing HTML preflight/DOM/resource checks, stages a supplied template through clone_for_staging/prepare_and_reopen_staged, and builds a separate result. Combined/depth/image errors do not publish into the borrowed template. The real templates, held paragraph and complete package-byte assertions remain. F344 changes Markdown projection only, not OOXML parser/writer, namespaces, schema child order, Source/Field input authority or resource allowance. Existing exact XML1.0 refusal stays authoritative. Final installed binding/CLI, schema/Word and full Source qualification are not inferred from these Native observations.

HLD10:2228 and :5348 state the exact six-tag/container/stack/priority/resource behavior and preserve the complete inherited gap/internal-core/code clause. The HLD's narrower tag admission and intentional resource-failure compatibility consequence match code. No new release/version or general HTML normalization is implied.

## Actual regressions and A-ID coverage

| Criteria | Inspected discriminator and actual applicable observation |
| --- | --- |
| A1/A3 | Core23 exact marks/nesting/delimiters/link/heading, unsupported aliases/case/attributes/space/block/comments, code/escaped forms. Expected three-mark vectors and dropped counts are explicit. Actual original Base child101 and fixed/current success exist. Final core23 representation is freshly executed after its local same-type alias correction. |
| A4 | Projection strings, partial misnest recovery, crossed delimiter parents, same-depth siblings, empty pairs, original multibyte ranges and mixed image diagnostics. Unmatched raw is dropped, not passed through. |
| A5 | P1-P15 check parser event/range membership before exact Error::Html location/message. Actual original/fixed outcomes and retained-vs-diagnostic hard-cut exception are preserved. Actual public9999raw+1image succeeds at10000combined,10000raw+1image refuses with the exact combined-limit error. Separate real producer counts qualify that fixture. DOM near/over/deep and actual template-byte preservation are covered. |
| A2/A7 | The original22800 writer fixtures/nonwhite vectors and inherited18pins survive. The extension records all22800 inputs:22380 qualified accepts,420 exact code_point11 /word/document.xml refusal controls with actual written/projected forbidden-codepoint provenance, unexpected0. Five empty accepted outputs require empty original vectors and zero diagnostics, not a waived nonempty row. All14bounded label witnesses compare complete text/mark/code vectors without whitespace filtering, then reexport text. Current F337 and F203 controls pass. |
| A8 | Actual direct/options/file/image/template and UTF8 tests, five old fx217 controls, real missing/traversal-image refusal and unchanged package/held facts. Public delegation remains the same. Installed Python and CLI union remain final debt. |
| A6/A9 | Full14actual generators, both external judges, full Native import-reexport and seven real samples/hash49 remain pending at the final union. Bounded witnesses, modeled alternate reader classes and importer agreement are not substituted for those oracles. No baseline is changed. |

Independently inspected the corpus classifier rather than accepting totals: it partitions actual written/pinned-parser output containing VT, batches only ordinary inputs, preserves every row identity/vector, treats unknown ordinary errors as failures and accepts refusal only for exact code_point11/document-part errors with actual forbidden input provenance. It does not skip the540-labelled family, sanitize characters or broaden XML admission. Old fixed1/corpus2 failures and corpus3 correction remain historical, with newly composed results separately identified.

Composed-runtime1's independently authenticated52-member manifestef3b08cc supplies actual build0 and12named functions PASS. Current bounded Native14 all14, whole22800, inherited Native7, corrected cleanup/file/options and F337/F203 controls are real current composition observations. Native14 reexport checks text, not a fabricated full second import mark oracle. Existing pure constant-input importer assertions are consumed only across unchanged production/test/dependency boundaries. The changed writer does not occur in those fixed literal inputs. Old whole-source catalogs are not relabelled as final execution.

## Mutants, meaningful kills and exact restoration

Independently read the actual mutation patches, source hashes, preserved binary hashes and named failed assertions. Nine planned mechanisms have compiler0 plus semantic101: N1 recognition, N2 del mapping, N3 uppercase admission, N4B actual retired-segment raw passthrough, N5 search below stack top, N6 parent-identity bypass, N7 retirement bypass, N8 real validate_dom depth bypass and N9 original-range shift. N8 fails the actual over-depth public Err assertion. N9 fails exact bytes2..5/6..10 versus shifted3..6/7..11, preserving the separate image range.

The original EOF-only N4 compiles0 and passes its fixture. It receives zero kill credit and no global-equivalence claim. N4B is the actual same-slot refinement at the exercised flush. First supervisor failure/survivor and recovery are preserved, not hidden as successful first attempts. N7's new discriminator first proves two real paragraph containers, opener0..4 and later text7..17. Shipping returns the diagnostic limit for the retired opener and retained-text limit for its live companion. The bypass fails exactly that semantic distinction.

Gold1's complete5048 restoration and rebuilt six-function HTML GREEN are preserved. Independently compared its whole importer production prefix and all three actual killer functions to final source, byte-exact. No stale binary or compiler101 is counted as a kill. Mutation work is on one original physical tree/target sequentially, with actual frozen-source/child receipts and no target sharing.

## Strict and final applicability

Strict1 fmt/check pass then Clippy101 has only the recorded new non-Drop held-reference drop and complex core23 tuple annotation. The failed attempt retains its real outcome and supplies no later gate credit. The two exact lint deltas remove only the no-op drop and introduce a concrete same-type local alias. They change neither production nor inputs/assertions/killer bodies. No allow attribute or erased case is used.

Strict2 actual fmt, all-target/all-feature check and strict Clippy for rdocx, prose,26 adapters and diff checks each return0. Final-runtime1 separately compiles the exact final lib/regression source, positively lists both artifacts and freshly passes options/file/template, retirement-cut and core23. Final artifacts18db9e23768d59277adddf696b7678e92905a3f9e3a7a6c0bbf953e017880bc2 and6da385a73f179ddcdca12a6c06467b9cc1db5aa6642e190d106ab38145c03796 authenticate. Other previously successful functions remain applicable across their exact unchanged source/frontier, not invented reruns.

Read actual per-child argv/PID/identity/deadline/waited-exit/source/log receipts. Deciding builds/tests have no timeout or signal. CONFIG retains Rust1.97.1, pinned Python3.12.13, locked/offline/jobs2,8MiB stack and semantic DEV/TESTopt1. Functional results do not establish timing, RSS, native Office or transitive resource acceptance. Setup stops, N4 survivor and strict1 remain separate from final success.

## Handback and pending gates

This full implementation pass finds no defect, smell or nitpick and closes no final delivery gate. Normal feature-local preparation, actual reviewed integration and integrated genuine LOCAL provider qualification remain INT responsibilities. F351 still requires that real completed provider source, not merely this report. Plan remains approved with final debt preserved.

Full14actual producer spaces through BOTH external readers and Native import-reexport, all exclusions, seven samples/hash49, complete suites, installed Python/WASM/CLI/bindings, Word/schema/Source/resources, three-host SemVer/hostedCI/F286/quiet RSS-timing/fullverify/sprint-review/delivery remain pending. Baseline49a15fbb00 is exact and never re-recorded. No final measurements or oracle passes are inferred.

No Source, fix, formatting, Cargo, target/process operation, executable replay, packet/seal, progress, plan/status, approval, commit or preparation action occurred. Only this designated canonical report was written. Review ENDED and all report/control ownership returned to INT, with no automatic remediation or F357 continuation.
