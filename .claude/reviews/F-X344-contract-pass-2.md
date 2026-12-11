# F-X344, full design contract review, pass 2

Reviewer: Codex /root/contract_334. Independent of Root's revision4 design, the F344 custody prototype and the priority algorithm author. Full contract audit, not implementation review or approval. Only this private review file is written.

Verdict: 0 defects, 0 smells, 1 nitpick. Original S1 is closed at the documentary mechanism level. N1 remains before full design closure. No new shipping finding is established and no Source or runtime gate is passed by this review.

## Defects

0 defects.

## Smells

0 smells. The original delayed-diagnostic S1 remains closed by the adopted segmented rule and explicit unresolved-at-cut compatibility exception. Product implementation and runtime qualification remain pending.

## Nitpicks

### N1, restore the required machine-consumed contract sections

`.claude/plans/F-X344-design.md:25`, `:65` and `:106` contain useful public-consumer, numbered A1-A9 and execution prose, but the complete revised plan has no `## Consumer map`, `## Behavior contracts and evidence`, `## Dependency readiness`, `## Acceptance criteria` or `## Test matrix` sections. The A-IDs are under Acceptance and test placement, and the concrete priority matrix resides in an external private note. The canonical plan therefore does not expose the required contract structure for its implementation and review consumers.

`.claude/WORKFLOW.md:350-364` explicitly specifies these machine-consumed sections. `.claude/commands/design.md:308` refuses a new or revised design lacking the consumer map, numbered acceptance criteria or discriminating test matrix. This is active draft revision4, not a historical completed plan exempt from the requirement.

Reorganize the existing material under those exact canonical headings. Map the actual direct/options/file/local-image/Python/CLI consumers, their caller context and lifecycle boundaries. Retain A1-A9 and local/final evidence, add the compact discriminating matrix with row identifiers and the wrong implementation each rejects, and state actual F335 dependency readiness plus the current F337 contract consumed. The existing 23-case, 15-priority, container, source-range, atomicity and 14-space material supplies the substance. This requests no new runtime before approval, API, acceptance expansion or second inventory/plan. Preserve the approved priority section verbatim while adding references to it.

## Substantive contract audit

The exact six complete InlineHtml spellings at `.claude/plans/F-X344-design.md:29` match the writer fallback contract. Attributes, aliases, case/whitespace variants, comments and block Html remain diagnosed, while Code and escaped Text remain literal. Empty pairs have an explicit zero-character policy. The actual importer at `crates/rdocx/src/html.rs:636` currently drops Html and InlineHtml, so the new pair admission is an intentional behavior change. No unchanged or new public signature, binding, generic framework, Source authority or budget is being inferred.

Same-container top-stack pairing at plan31 is coherent with actual End retirement in plan43. Parent openings can span a nested delimiter child, but a closer inside another container cannot close the parent. Siblings of equal numeric depth cannot inherit unmatched openings after the actual exit. Mismatches neither search below the top nor pop another mark, preserving the stated partial crossed-tag recovery. The sibling, cross-parent, nested-delimiter, empty and exact-range controls discriminate these rules. Their actual parser membership and product outcomes remain required rather than presumed.

The entire Original-event failure priority section is byte-exact to revision3 in HEAD. Its admission order agrees with the existing input guard at html.rs578, event guard590, per-event depth/retention596, source bookkeeping624 and immediate diagnostic636. Segments flush definite drops in original ordinal before the next event. At a failed event only admitted definite drops arbitrate, live openings remain unresolved, and no suffix is requested. Real End/EOF retirement is explicitly distinct. The acknowledged cut compatibility consequence and bounded additional allocation/lookahead avoid promising impossible old diagnostic priority for all six-tag inputs. Original S1 has no remaining mechanism ambiguity in this full audit.

Actual DOM and output enforcement remains downstream of successful projection. The public path html.rs891 projects, invokes the shared HTML/template importer, checks source element count/order at901/909, maps original ranges, checks combined diagnostics at922 and stably sorts at934. Local-image import projects before discovery at763 and later delegates the same options path at862. Open/read/UTF8 and template staging retain their actual outer ordering. Python document.rs13541/13552 delegates through imported_text, and CLI commands.rs788 uses the local-image entry point. The draft requires those distinct caller controls and does not confuse private configurable Limits with actual public combined-limit execution.

The proposed 10000-comment plus unresolved-image combined-limit fixture is a concrete callable test recipe, not a claimed observation. Its event membership, independent projection/HTML diagnostic counts and 9999+1 partner must be qualified first. A failed premise must be preserved and routed. No currently closed design premise demands a new budget seam or execution before draft approval.

Current F337 writer b6398b97 retains code_span padding/line-ending behavior at markdown.rs959, code_text at951 and special-character code transport at1075. The original A12 trade pin is actual regression_test.rs406949/406965/406972. The literal versus special no-break and positional-tab guards remain at407264. The plan keeps their exact outcomes and separates already owned F349 projection losses from unexpected F344 loss. No whitespace filtering, expected-character deletion or old exclusion flag may silently waive new failures.

The 14-space final campaign retains separate inline/document producers, seeds and indices, original expectations, both independent readers, Native import/reexport and current F337 exclusion replay. Historical counts are not current importer evidence. Bounded witnesses from every label supply local composition only. The full final union explicitly includes separately labelled F351 br and F349 repairs without pretending F344 implements either.

The proposed genuine LOCAL gate at plan118-122 is substantively a Native regression gate: actual core23, priority15, container/resource/public/file/image/template/current-code controls, bounded 14-label Native witnesses, nine meaningful compiled mutations, affected strict checks, HLD10 and independent clean review. It contains no unperformed external-oracle-only dependency gate. Actual success and integration as a consumer ancestor are required before F351 claim. The plan correctly leaves its approval pending and preserves final oracle/corpus/hash/binding/native/CI obligations. This review does not approve that gate or mark F344 done.

N1 aside, HLD10 is the bounded intent file list. The repinned HLD10 import and Word chart text export ranges and HLD12 pinned-reader paragraph exist and support the stated contracts. No HLD14 scope change, br admission, hash rerecord, lower/XML authority or new public API is hidden in the proposed implementation.

## Evidence and limits

Reviewed canonical revision4 SHA256 `253f7ed96efaa74d4eddb1946e08e8c7acbb4097c77185ad54ab3f4f27c9ca6e`, on sprint/s96.1 HEAD `526323a0591e61dd3f3829c2830702e7ccb47b77`. The only observed canonical dirty path was the assigned Root-owned F344 plan. HEAD revision3 is `67d1dd1c0879a7ff86b643cb4aeef226b36a50bcc3a27d533892a2921930a955`. Independently extracting the entire priority section establishes byte equality across these revisions.

Importer SHA256 `1239c9bd66afca10f2e320ec11ff462e69092eb77824f609de3befa79ef8d579`. Writer SHA256 `b6398b97e135f5b1b079a7a987696bfe0ec0386f7d3ca98c245e229f37ed7429`. Regression source SHA256 `be9ea68e3decf0e89f81e8a491fc33b8185063da4043c4df1decee3b8345477d`. Current F335 plan SHA256 `6f212e3c3dd9bb2f4e41933c5243c212ce7e94b2d65cc703fd83ce34aca827d3`, F337 plan `547c935035f5d3188029bed3edeed8bbc503a49954065df8105c3b1b50ccfd4a`. Baseline identity remains `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`. No hash checker or product test was run here.

Read custody original and read-only-r2 handovers, actual core23 logs and post-identity limitations, original independent readiness report8fb9df5d, the priority note b5a40f1d and manifest1de6c658, and full readiness4 handover6e880bae and recipe. Readiness4's three manifest members independently authenticate. The custody Base23 program's 11 mismatches and deep300 acceptance are observations, not asserting semantic RED or fixed GREEN. Its missing parser post-hash remains disclosed. Independent F368 pass2 `156231000719ae33671fd6c5e8fff7af418ba821f02deeffe4e9558b401b4766` supplies documentary affected closure only.

No Source edit, Cargo, executable replay, target mutation, canonical plan/status change, approval, commit or separate review seal occurred. Every new runtime case, formal original/fixed assertion, mutant kill, LOCAL gate and complete final qualification remains pending at its recorded boundary. Review pass ends with this file. All ownership returned to INT.
