# F-X370, Keep plain whitespace outside Markdown emphasis spans

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X337
**Test gate**: regression

Normal INT design under Q-S961-INT-104. At design intake the actual independent outside-writer finding was registered and not repaired. The feature-local implementation checkpoint below now records its reviewed repair, with integrated local evidence recorded below and final acceptance still pending. This is the sole F370 plan. F344 importer Source is suspended, with its passed exact-tag/resource controls and every unfinished gate retained. No Source grant or product success is supplied here.

## Problem and actual evidence

Independent composition report24814633 confirms that current writerb6398b97 loses a plain gap's undecorated status. Actual Native fixture s weighted seed335/index0 is written into a package and reopened, then exported and imported through fixed F344. One physical space run with no rPr becomes italic+strike bits6 instead of0. The retained Markdown places that gap inside em and del. Actual compiled artifact0f4560e1 and child101, exact physical fixture/code/log and all5036guards support attribution to the unchanged writer, not six-tag import.

render_inline at markdown.rs1358-1361 drops the whitespace-only piece into gaps. At1399-1416 open spans continue according to the next core's marks, ignoring the gap. At1511 the gap is emitted under those spans. Existing F203 explicitly keeps whitespace-only segments undecorated. Old F335 tests/judges filter whitespace, so their passing totals neither prove nor waive its marks. Preserve expected0 and the failed observation.

## Spec reference

- docs/hld/10-bindings-spec.md:5305-5345, Word chart text export/Markdown, exact delimiter/HTML fallback and current code-span semantics.
- .claude/plans/F-X203-design.md:544-549, whitespace edges and whitespace-only segments outside emphasis delimiters.
- .claude/plans/F-X335-design.md, accepted flanking, hard owner boundaries and current14space inventory, including the actual prior non-whitespace proof boundary.
- .claude/plans/F-X337-design.md, adjacent code-run joins and exact special-character preservation.
- docs/hld/12-testing-strategy.md:5525-5531, semantic export qualification and pinned two-reader final judgment.
- docs/hld/14-development-backlog.md, F370 Q104 scope and actual F337 dependency.
- .claude/reviews/F-X344-composition-triage-pass-1.md, D1 source/consumer attribution and VT evidence limits.

## Dependency readiness and compatibility

F337 is actually done, with current writerb6398b97. F335 is also actually done and its contracts remain the current composition. Claim only after independent F370 design approval on a fresh committed Base containing these providers, with one exclusive target and their progress/final debt read. F344 is not a formal provider dependency. Its existing fixed1 import is attributed discovery evidence, not borrowed proof for the F370 worker or an already integrated importer.

Public Rust Document::to_markdown() -> String and to_markdown_with_diagnostics() -> (String, Vec<String>) retain signatures. Low-level body and chart Markdown export, Python/WASM string exports and CLI conversion use the same existing writer. No options, defaults, unit conversion, new refusal, source authority, module, dependency or feature changes. Input models and packages remain unchanged. Direct HTML export is unchanged. Markdown bytes and the resulting gap formatting intentionally change where an old span incorrectly encloses a gap. Final SemVer and exact affected sample deltas remain explicit, never decided as a new release version here.

F203 edge/whitespace-only pieces remain undecorated. Whitespace genuinely inside an untrimmed non-whitespace core or a code span retains its existing behavior. This is not a general promise to round-trip direct formatting on every intentionally stripped edge whitespace or restore original lexical newline spelling. Do not erase correctly represented marks in the importer to hide a writer failure.

## Approach

Change existing crates/rdocx-html/src/markdown.rs only for production. Keep the existing pieces/cores/gaps/hard representation and delimiter resolver. A nonempty gap must end every open emphasis/strike span before its bytes are emitted and new spans start after it. Treat this as a span-ending condition, not a fabricated physical owner boundary or code flag change. Preserve empty-gap continuation, all actual hard boundaries, code merging and code-text escaping. The longest-lasting-mark lookahead must respect the same gap ending so planning and actual span closure agree. Reuse current star/underscore/HTML escalation and the existing actual neighboring characters.

No new trait, generic, public/private carrier, wrapper, parser, file or speculative abstraction is needed. No whole-output postprocessing, whitespace deletion, invented zero-width marker or blanket HTML fallback. Do not split internal code text or replace actual code spaces. Extra span closures remain bounded by the existing core/gap count. No timing or numerical improvement claim is made.

## Consumer map

| Consumer | Observable obligation | Local/final proof |
| --- | --- | --- |
| Native Document Markdown writer | Physical plain gap remains outside all emphasis/strike, text unchanged | Public source-package fixture and actual returned string, A1-A3 |
| Existing render_inline | Gap closure/lookahead agree, hard/code contracts remain | Existing crate test binary with direct cfg(test) functions, A2-A4 |
| Body, link, field/control/revision producers | Same actual pieces/owners reach the corrected writer | Focused Native producer combinations, A3-A5 |
| Chart heading/cell export | Existing one-line/escaping behavior unchanged | Affected exact-output controls and final current composition |
| Current Native Markdown importer | Correctly represented gap is not decorated by new output | Narrow public gap observation, with old F344 tag-loss limitations explicit |
| Python/WASM/CLI and both readers | Shared current output and final same-input semantic agreement | Final installed/binding/two-reader union, A6-A8 |

## Behavior contracts and evidence

| State | Required outcome | Discriminator |
| --- | --- | --- |
| Zero/empty gap | Existing same-mark continuation and code joins | Empty boundary is distinct from a space |
| One/multiple plain spaces or tabs between cores | No enclosing bold/italic/strike added by neighbors, exact writer gap bytes retained | Each mark/combination and partial overlapping neighbor marks |
| Leading/trailing or whitespace-only piece | Existing F203 undecorated placement | Avoid opening before or closing after gap emission |
| Internal core/code whitespace | Existing content and code mark semantics retained | Do not globally split or clear code text |
| Real field/control/revision/link boundary | Existing owner split and destination/link behavior | Physical zero-width boundary and actual gap tested separately |
| Unsupported target VT | Existing XML1.0 import refusal stays unchanged | No F370 sanitization or broad corpus waiver |

## Acceptance criteria

A1. Reproduce exact s seed335/index0 on current Native source, independently assert the actual source gap run has no direct emphasis/strike properties, retain the complete source/XML and expected0. Capture old returned Markdown and actual public gap observation. New output must place that same gap outside all three scopes with its original text and new imported gap0. Keep every other source character and the code c state explicit.
A2. Cover no/one/many gaps across all three marks and combinations, partial overlap and code/plain adjacency, leading/trailing/whitespace-only pieces. Distinguish physical hard boundaries, empty text and actual whitespace. Actual expected non-code gap policy is F203, not old whitespace-blind reader totals.
A3. Preserve internal spaces within a single marked core and code span, exact F337 joins and special-character distinctions. Retain current no-break/soft-hyphen/positional-tab and literal Unicode guards, with known F349 ownership unchanged.
A4. Direct writer tests use independently stated valid expected strings or explicit token placement, not a copied implementation or same-writer parser. Existing Native public import may prove the narrowed gap result even though its pre-F344 raw-tag behavior cannot prove all non-whitespace marks. Label that limitation. Final full source/mark parity requires actual composed F344.
A5. Body runs plus supported simple/complex fields, hyperlinks, content controls and accepted revisions retain exact visible text and owner/link policy. Source input/held models remain unchanged. Relevant old writer controls must actually run after this semantic change.
A6. Compose the separately labelled writer repair into F344 before its strict current-writer LOCAL gate. Preserve F344 expected plain gap0, all14label witnesses, full14counts, both final readers/Native import-reexport and the entire excluded-class inventory. Do not mark the s failure accepted or filter whitespace.
A7. Preserve all22800original F335 fixtures, expected non-whitespace character/mark observations and all unaffected exact-form pins. Only the specifically inventoried gap-enclosing exact forms may change as the separately reviewed behavior delta below. F344 separately completes uncredited admitted rows and classifies actual-written VT candidates individually, with no540row skip/refusal assumption or XML guard weakening. This is unchanged target policy, not another F370 product feature.
A8. Run meaningful compiled mutants, affected strict scoped checks/HLD10 and actual independent microscope0D0S0N. Seven sample Markdown and49hash differences are checked on final integrated source, with every actual intended gap-format delta separately declared/reviewed and the49baseline never re-recorded. All final native/Source/binding/CI/SemVer/performance/delivery riders remain due.

## Test matrix

| Case | Wrong behavior rejected | Local/final |
| --- | --- | --- |
| Exact s physical fixture and gap0, both gap positions distinguished | Next-core marks decorate a plain gap, or wrong source gap identified | Local actual Native writer and narrow importer |
| Bold/italic/strike combinations, partial overlap, multiple spaces/tabs | Close only one mark or treat only ASCII single-space | Local |
| Empty/hard boundaries, code spans and internal core whitespace | Clear code flags, split internal content or cross an actual owner | Local |
| Real body/field/link/control/revision producers | Private helper-only result with wrong public piece context | Local affected Native |
| F335/F337 exact current guards | Broad fallback/escaping/join regression | Local unique controls |
| Full14current writer through both readers and composed Native import/reexport | Non-whitespace-only proof or old producer as current coverage | Final integrated once |
| Mutants and exact restoration | Failed build as kill, repinned gap6 or hidden whitespace filtering | Local |

## Test plan

After independent closure, claim normally from current canonical and use one fresh worker/exclusive target. Add tests to existing markdown.rs module as direct #[cfg(test)] test functions and to regression_test.rs only. There is no existing test submodule in markdown.rs and no new module is selected. No new integration binary. First compile actual old writer with the desired Native gap0 assertion and independent source/run/bytes premises. Existing public importer is used only for the narrow gap result it actually exposes, with its separate raw-tag limitation recorded. Preserve compiler/artifact/membership/semantic outcomes. No absent helper, setup failure or whitespace-filtered expected sequence supplies RED.

Implement the smallest gap-ending and matching lookahead change. Execute the same actual gap cases and targeted existing F335/F337/owner controls after freeze, with exact source/config/cwd/artifact receipts. Batch related cases. Use pinned Rust1.97.1, locked/offline/jobs2, stack8388608 and explicit semantic profile, with no performance claim. No source writes while Cargo is active.

Meaningful variants: keep the old gap continuation, close only italic but not strike, reopen before writing the gap, drop a gap, force whitespace to a code core, and ignore a true physical owner boundary. Each claimed kill requires compiler0 and a named semantic assertion, followed by exact restoration. A lookahead-only variant may be equivalent for a fixture and cannot be counted as killed without a real discriminator. No fixed killed total replaces actual meaningful coverage.

Affected fmt/check/strict Clippy, existing-file HLD10, prose/adapters/diff and independent microscope until0D0S0N qualify local implementation. Full14external readers, complete Native source/mark comparison on actual F344 composition, seven samples/hash49, installed Python/WASM/CLI/Word/schema/Source/SemVer/CI/F286/fullverification/review/delivery run once in the final union, with applicable focused integrated F344 controls before its LOCAL gate. Do not call final reader results passed locally.

### INT-approved genuine LOCAL writer-provider gate

For the F344 composition checkpoint, INT approves actual current Native writer old/fixed gap discrimination, exact source identity/plain-gap premises, complete local matrix/affected public contexts, preserved F335/F337 controls, meaningful compiled mutations/restoration, strict scoped checks/HLD10 and actual independent clean microscope. This is an actual Native writer regression gate, not an unperformed oracle-only gate. Independent review and explicit INT approval of this exact LOCAL contract precede any provider completion. Plan stays approved and all final riders/ledgers remain pending at such a checkpoint. No provider completion is inferred now.

## HLD impact

- docs/hld/10-bindings-spec.md

State the existing intended whitespace-edge/gap rule under Word Markdown, retaining internal-core/code whitespace and exact current owner/delimiter/code behavior. HLD14 already owns Q104 registration. No append-only product changelog or fabricated built state.

## Risk routing

Shared semantic writer and parser/serializer output earns same-input Native/binding/CLI/WASM and both-reader final comparison, actual qualified source/owner controls and raw text preservation. Grammar/code/flanking changes earn zero/one/many and hard/empty/gap variants plus exact F335/F337 controls. No public signature, numeric/unit/font/layout/dependency/newmodule/trait/generic change. Actual Markdown-byte changes have a named behavior owner and final SemVer disposition. Source/resource identities, limits, atomicity and final F286 measurements are unchanged, never borrowed as style/field credit.

## Open questions

Q-F370-1 adopts closing emphasis/strike before nonempty gaps and respecting that ending in lookahead, preserving the existing undecorated-gap versus internal-core/code distinction. Q-F370-2 proposes the genuine LOCAL Native writer gate above. INT adopts the recommendation for independent closure under the standing ruling, no user question. Actual independent closure and INT approval are recorded below. Claim and local product proof are recorded in the preparation checkpoint, with integrated qualification and final riders pending.

## Implementation checklist

- [x] Independent contract closure and INT design/LOCAL approval.
- [x] Normal current-Base claim and genuine old-source Native writer gap RED.
- [x] Smallest existing-writer fix, current gap/context/code GREEN and HLD10.
- [x] Meaningful compiled mutations/restoration, strict scoped gates and independent microscope0D0S0N.
- [x] Normal prepare/integrate and actual approved LOCAL qualification if earned, final riders retained.
- [ ] Full integrated14space/two-reader/Native source parity/sample/hash/binding/Word/risk union and final delivery.

## Contract closure

All public operations already exist and retain signatures. Actual independent D1 identifies the physical source and publication cause. Proposed local proof distinguishes the narrowed pre-F344 importer observation from full current source/mark parity, never using an unintegrated private binary as the worker's current producer. No new policy or trait is needed. Actual independent closure and INT approval are recorded below. This plan supplies no Source grant, product GREEN, LOCAL completion, baseline update or final acceptance.

## Contract pass1 exact-form reconciliation

Actual independent fullpass1 reportc896729a records0defects1smell0nitpicks. S1 identifies the difference between preserved22800semantic rows and exact-form pins that encode the defect. INT adopts its recommendation within this existing repair. Keep every original fixture and expected non-whitespace character/mark vector, every row and every unaffected exact-output assertion. Never delete the forms inventory or reinterpret old whitespace-blind totals as gap-mark coverage.

The initial affected pin inventory is the D1-derived exact form at canonical regression_test.rs:406928, whose space stays inside strong/del, and the exotic form at:406937, whose U+0085 gap stays inside del. Their containment assertion at:406941 must receive only independently justified expected-form changes caused by the approved gap-ending rule. Retain literal old bytes and actual fixed bytes, original producer inputs, independent source-gap policy and direct placement proof as a separately labelled F370 delta. Establish actual new literals during implementation rather than inventing unexecuted outputs here. If another exact-form pin changes, identify its precise gap cause and obtain INT disposition before updating that expectation. Unrelated exact forms remain unchanged. No baseline recording, corpus skip, broad repin or lost expected character is permitted.

For multiple spaces/tabs, assert exact WRITER bytes. The existing Markdown/HTML importer may collapse ordinary whitespace and is not a lexical whitespace oracle. The decisive Native old/fixed gap assertion uses the single ASCII space in the actual s fixture. The existing markdown.rs module has no unit-test submodule, so add only direct cfg(test) functions in that existing file/test binary, with no new module or visibility seam. At contract pass1, the current Native gap failure was unexecuted readiness, predicted italic-only2 under old raw-tag-dropping import, not borrowed fixed-F3446 proof. The actual formal Base and fixed observations are recorded in the preparation checkpoint below. Independent closure and actual worker proof are recorded here. Integrated evidence is recorded below and final gates remain pending.

## INT design and genuine LOCAL approval

INT consumes actual independent fullpass1 c896729a,0defects1smell0nitpicks, and affectedpass2 80d904db,0defects0smells0nitpicks. The exact-form inventory and direct cfg(test) placement corrections close S1 without changing the two-condition mechanism, Native writer gate, original source/character/mark expectations or final obligations. Root read both entire reports and authenticated reviewed ef912a39. Draft/intake policies each pass256tests2skipped.

Approve this contract and its exact genuine LOCAL Native writer-provider gate under the standing ruling. Actual Native writer old/fixed/source-gap proof, bounded complete local matrix, precise affected-form disposition, meaningful compiled mutants/restoration, affected strict checks/HLD10 and independent clean implementation microscope must actually pass on the current claimed worker and integrated source before any provider checkpoint. Final14spaces/both-reader/full composed Native parity and every named final rider remain pending, with planapproved/no delivery ledgers at a qualified prefix. No product success, Source lease, waiver, baseline change, push or tag is supplied by approval. Normal fresh current-Base claim precedes implementation. F344 remains suspended until the separate reviewed writer repair is composed.

## Feature-local preparation checkpoint

Normal formal worker work/f-x370-codex uses actual claim Base fcdc609c4b5c5412e178bd431458680c785000a9. Behavior commit 801226c4438d13a9daeadf5381d60ee9af7cef91 contains only the reviewed writer, existing regression entrypoint and HLD10. Source/test/HLD match independent microscope304605e10f568b0389a45e345d3b2cc078b686f77e995be814c4191b18c7c998, actual0defects0smells0nitpicks. This preparation updates feature-local metadata only. Status stays approved and shared delivery records stay unchanged.

Actual Base3 compiler0 reaches the desired-gap assertion in all7 admitted Native modes and fails there. Exact-s source gaps are plain0, old current legacy import decorates the second gap italic2. Fixed2 compiler0 gives gap0 in all7 modes, preserves full visible text/code/package bytes, and passes all original22800 semantic rows plus18 form pins. Only the two inventoried literals change after actual fixed output and independent placement proof. Both F337 and five F203/line-ending controls pass. The separate legacy raw-tag loss is not claimed repaired or qualified as full nonwhite parity.

Six actual shipping-source mutations compile0 and execute named semantic failures. The lookahead-only variant passes these fixtures and receives no kill credit or global equivalence claim. Full5046 inputs restore exactly and shipping HTML rebuilds GREEN. Two final comment-only changes have explicit source applicability, not false whole-catalog identity. Final HTML freshly rebuilds2PASS plus five existing affected controlsPASS. Check and strict Clippy for both affected crates with all targets/features, fmt, prose,26 adapters and diff checks all pass. Rust1.97.1, locked/offline/jobs2, stack8388608 and DEV/TEST opt1 are semantic evidence only, with no timing/RSS/native claim.

Immutable implementation evidence remains /private/tmp/rdocx-s961-f370-codex-evidence, HANDOVERc70fcf21 and313-member manifest44e14b574867b572cb215760c99c80e2e6fedae9fd5a0758f47b2e3a46b7da20. Failed compiler/premise/format setup stages remain distinct. Final reviewed source catalog bff85679 and complete diff525b2b05 remain exact. No product tests or Cargo rerun is earned by this metadata preparation.

The structured handoff uses sprint-final-acceptance and actual behavior Head801226c4. INT alone may integrate, execute affected current-composition checks and qualify the approved genuine LOCAL writer-provider prefix. Preparation supplies neither integration nor LOCAL completion. Full14 spaces/both external readers/full F344-composed Native parity and reexport, seven samples/hash49, installed Python/WASM/CLI, Word/schema/Source/bindings/resources, hosted CI/three-host SemVer/F286/RSS/full verify/sprint review/final delivery remain pending. The49 baseline a15fbb00 remains unchanged and is never re-recorded. Any actual final Markdown sample delta requires review under this named plain-gap behavior owner.

## Actual integrated local writer evidence and reviewed checkpoint

Actual source integration f8deb2aef63e0c5095fc0835fec2e2b55f621b72 consumes behavior801226c4 and prepared3f0cfc5d. Durable handoffbfd22943 is consumed and absent from the integration commit. All358 compile inputs, HLD10, acknowledged contract and actual independent microscope304605e1 match the final worker. Canonical neighbors were documentation/review metadata only. The squash had no conflicts or semantic reconciliation, so its actual scoped evidence remains applicable without another product run.

Actual current Native7 modes show genuine old gap RED and fixed gap0, preserving source/code/text/package. Direct32/partial/eight controls, original22800 writer semantic rows/all18pins with exactly2reviewed literal deltas, F337/F203 and finalHTML controls pass. Six fresh compiled semantic mutants fail101 and restore exact5046, M7 has no kill credit. Final comment-only Native applicability is precise, finalHTML freshly rebuilt. Strict both-crate/all-target/all-feature checks and Clippy, fmt/prose/adapters26/diff and independent0D0S0N apply. Root authenticates all313packet members manifest44e14b57 and consumes that proof. Reviewed-status policy passes256tests2skipped, logd48de07c.

The approved integrated local Native writer gate is satisfied. F370 remains reviewed/in-progress/codex with planapproved until final acceptance. No formal dependency completion exception or done/owner-clear record is used for this newly found composition repair. F344 already has its formal F335 provider and must actually compose this separate writer Source before its strict Native14/local gate. That composition remains pending, with no expected gap repin/filter or final-parity claim.

Every full14space/both-reader/F344-composed Native mark parity/reexport/sample/hash49/Python/WASM/CLI/Word/schema/Source/resource/hostedCI/three-hostSemVer/F286/quietRSS-timing/fullverify/sprintreview/delivery obligation remains pending. No final plan completion, AS_BUILT, SPRINT_TRACKER, push, main merge or tag. Baseline49a15fbb00 is exact and never re-recorded.
