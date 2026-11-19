# F-X394 revision10 reader contract, pass 1

## Verdict and independent scope

New defects: 1. New smells: 0. New nitpicks: 0.

The selected numeric mechanism has one concrete private initialization gap described below. Its other bounded policy and actual-call statements preserve the source-backed distinction between a successful scalar calculation and live parser authority. Whole-plan closure remains BLOCKED independently on the retained B1/B2/B3/B4 and provider work. This is a source-only contract review, not an implementation, parser result, performance qualification or approval.

I authored neither revision10, its research or earlier revisions. Root selected the direction and native19 authored this revision. I read the author handover first, the whole changed contract and preserved directions, current plan/progress/shared state, prior independent reader report, relevant source/provider pins and actual current consumer/custody paths. Applicable AGENTS, canonical WORKFLOW, design closure and risk-routing instructions govern this pass. Only this report is written. No candidate/parser/AST/compiler/import/function/test/probe/helper/runtime, Git/status/source/Target, process wait, held-tree, authority or cleanup operation occurred.

P denotes `.claude/plans/F-X394-design.md`. G denotes `.claude/scratch/F-X394-progress.md`. E denotes `/private/tmp/s961-f394-r10-author1`.

## Authenticated revision and protected acceptance

The sole current plan is160681 bytes, SHA-256 `6ba01e7710dded74af0dbb6d52b3e339789311896587793864e43df6fccc4e30`. Progress is38599 bytes, SHA-256 `42658506e9083f17178a6bb7155e779f1e87a7baf15b47e54008bc0e39aec9fd`. Both actual canonical texts equal their preserved AFTER images. Plan status remains draft and the shared F394 rows remain pending/unclaimed.

Independent enumeration and hashing matched E's27 payload members and four descendant directories, complete membership and every recorded byte length/hash/full mode/mtime/single-link row. BEFORE retains whole revision9 plan3d59fa9d, actual progress6966ec5a and independent reader report73201b60. The preserved revision9-author and source-research packets match their recorded rows. Both whole forward and inverse directions for plan and progress regenerate exactly, with progress append-only. E/BEFORE-PRESERVATION.json remains separate documentary evidence of the original author preservation, not new execution authority.

All15 source/provider pin hashes and sizes match actual current files. I independently located and compared the exact original/current protected chunks rather than accepting their author booleans:

| Protected contract | Bytes | Current first line |
|---|---:|---:|
| Acceptance criteria | 4300 | 1751 |
| Exact measurement contracts | 7809 | 1774 |
| Test matrix | 2955 | 1902 |
| Test plan | 3629 | 1926 |
| HLD impact | 485 | 1968 |
| Hash harness | 247 | 2006 |
| Q291 exactly-once protocol | 2929 | 1076 |
| Selected geometry-only block | 1593 | 1201 |

All eight are byte-exact to revision9. Thus all14 A-rows, eight supplied synthetic calls, ten unreduced public edits, separate open/save, original79+5 meanings, local0/general RunText1, saved100/400, three observations/median, unrounded large<=1.5*small+1ms and original caller clock remain conjunctive. The5ms proposal is still not an adopted threshold or observed result. The revised risk section adds the selected Rust-only surface riders without dropping original acceptance.

## Defect

### D1, pending bag initialization has no selected callable across its private module boundary

`P:1437`, `P:1456`, `P:1470`, `P:1569`.

The selected type is defined in `rdocx_oxml::borders` with private `entries`. The substantive factory that must create and return the initially empty pending bag is the `CT_Document` implementation in the sibling `document` module. The contract explicitly selects no empty/default constructor or builder, and its listed private forwarding operands require an already constructed `TabPositionFacts` bag. Rust's sibling module cannot initialize `TabPositionFacts { entries: Vec::new() }` through that private field.

This affects the first call with offered=None, including a valid document with no tab positions at all: the selected public return is `(Self, TabPositionFacts)`, so a bag must still be constructed. Neither a first tab hit nor a populated return from a prior invocation can seed that first pending bag. There is no existing type or callable supplying the construction, because this is a newly proposed type. Making the entries public or accepting caller tuples would violate the explicitly selected opacity and parser-only population rule. No compiler failure was executed or claimed here.

Select one narrow internal initialization boundary. For example, define `pub(crate) fn empty() -> Self` in an inherent `TabPositionFacts` impl in borders.rs, returning only the empty Vec, and permit the sibling document reader to call it. Keep entries private, external populated/default/tuple injection unavailable, and parser population at the actual reached scalar calculation. This is a crate-internal empty construction, not a public populated constructor, extra parser, callback or new persistent owner. Alternatively specify another complete callable arrangement that can actually create the private pending bag before the existing shared read. Reconcile the explicit no-empty-constructor sentence and the selected declarations before treating this bounded component as closed.

This is an inconsistency in the newly selected construction/custody contract. It is distinct from B4's already explicit later API/layout/SemVer/runtime qualification debt.

## Source-backed numeric and live-work boundary

The selected successful calculation is real. `crates/rdocx-oxml/src/properties.rs:544` implements the fixed `parse_integer_measurement<T: TryFrom<i64>>` grammar. For its tab-only signed-i32 instantiation, exact raw UTF-8 lexeme determines successful output. Element and attribute names contribute error diagnostics. No Err is memoized, so a hit does not need to invent an old error or substitute diagnostics from another element.

The declared decimal/range cases agree with this helper:1.5/-1.5 give2/-2 without floating point, exact range is checked before rounding, and2147483647.1/-2147483648.1 refuse as i32. Exponents, absent digits, whitespace and nonfinite spellings retain their original refusal. The exact key does not collapse leading zeros, plus signs, decimal spellings or numeric references. Size/Space unsigned border decoding at `crates/rdocx-oxml/src/borders.rs:47` supplies no signed TabPosition proof.

At that file`:644`, the real constructor performs `word_prefixes_at`, actual attribute iteration/errors, raw UTF-8 conversion, Word attribute qualification and TabPosition selection before the proposed substitution at`:661`. A matching value under a foreign/rebound attribute cannot make that expression reached. Later attributes and errors remain live after a hit. Start/Empty tab branches at`:728` and`:741` still parse actual elements and assign source_occurrence from current tabs length. The selected fact carries no occurrence, namespace, owner, Field, accepted-tab or admission authority.

The real substantive direct-body chain is lower `document.rs:13857` and`:13886`, `text.rs:15049`/`:21423`/`:21499`, `numbering.rs:1444`, `paragraph_properties.rs:804`/`:873`/`:972`, then `borders.rs:767` and its actual tab loop. Those existing functions and observations support the proposed optional forwarding path. The plan names both WordParagraphReadOutput additions, old literal/destructuring updates, sequential reborrows and None defaults. Nested/table/control/revision branches remain original work and are not falsely called memoized.

The new document entry preserves actual `admit_word_source`, control construction, shared substantive admitted reader and debug enter/leave boundaries at lower `document.rs:14271`. It returns the actual CT_Document. It does not call a complete old parser and then parse/walk again for metadata. Offered facts remain immutable and separate from newly collected pending facts. Pending publication occurs only after the entire document succeeds. Later parse failure returns its actual original Err and no new bag. These selected requirements correctly preserve Q291's exactly-once protocol, subject to fixing D1's construction seam.

Optional insertion reserves both an entry slot and raw String capacity before copying. Decline omits metadata while retaining the real parse/result, with no new input error, mandatory infallible metadata copy or repeated parser. Existing mandatory allocations remain unchanged. No public population or mutable tuple injection is selected. This is a source design statement, not an observed allocation-failure control or a compiled lifetime proof.

## Actual invocation and comparison custody

The actual Native conditional consumer is `crates/rdocx/src/document.rs:28686`, where `CT_Document::from_xml(xml).ok().as_ref()` is compared with the current document. Authored nested-story relationship qualification and the existing proved/kept parsed-model branches precede it. Parsed-byte accounting remains before this actual read. The subsequent serialized-main comparison remains actual. This is one conditional fallback, not every ordinary Issue455 save or edit.

The selected invocation owner starts None in `saves_as` at Native`:30761`. Its concrete optional mutable owner operand passes through saved_package`:30982`, staged_current_output`:30968`, prepare_staged_output`:31270`, prepare_staged_package`:31139`, prepare_staged_package_in`:31157`, canonicalize_drawing_ids`:28463` and canonicalize_all_drawing_ids`:28655`. I checked these actual signatures and preparation order. The table preserves original arguments, returns and template tuple/lifetimes, and separates F297 read receipts and unselected broader block receipts.

The same owner is sequentially reborrowed for receiver then other in both reread and ZIP routes. Receiver preparation and reread/write finish before other preparation, preserving original first-error order and exact comparison. Only a successful new document parse replaces the owner by moving its returned pending bag. On Err the old offered bag remains and the original `.ok()` false-comparison behavior is retained. A new parse error is not propagated where the old consumer swallowed it.

Noncomparison, direct staged, template and debug independent-reference callers supply None. The unchanged-main fast branch creates no extra read. No bag survives this comparison into independent binding preparation/publication. The selected fields do not introduce a persistent Document/host/TLS/model edge, change the preserved geometry-only opening slot or select writer-decimal/whole WriterBytes reuse.

## Costs and retained blockers

The selected unsorted Vec explicitly costs O(N*K) offered lookup/pending dedup comparisons plus actual compared bytes, key copies and retained capacities. Unique collection can be quadratic. Arbitrarily long leading-zero input is accepted by the original grammar, so the raw scan/comparison/copy and simultaneous immutable offered plus pending retention are material. Moving a returned bag adds no key copy but replacing it may lose earlier useful keys. Those limits are correctly disclosed at `P:1579` rather than called constant-time lookup, a transaction cap or performance gain. Their compatibility with original A2/A5/A12 remains unresolved.

The mechanism's source-proposed semantic/work controls remain UNEXECUTED. No first parse, successful hit, exactly-once error schedule, allocation decline, new artifact, final source or latency/RSS qualification follows from this review.

Existing distinct whole-plan blockers remain:

- B1 lacks complete effect-preserving whole child emission. This scalar read memo supplies no writer bytes and does not remove current Field or writer events.
- B2 retains persistent/cold scalar transport, current-host eligibility and first-edit bounds. The invocation-local memo is explicitly separate from those missing contracts.
- B3 retains whole transaction fanout and broader receipt-search bounds.
- B4 retains concrete layout, Send/Sync/lifetimes, compatibility/package/docs/SemVer and complete reference-observation qualification, plus actual ordinary public baselines and threshold.
- F298 approved LOCAL completion and integrated ancestry remain prerequisites to claim, with original provider/final riders still due.

These existing blockers are not new findings merely because this bounded component does not solve them. The complete Issue455 acceptance, source/Field, installed Native/Python/CLI/WASM, Word/schema, unchanged49 baselines, quiet final resources, authorized hosted CI, three-host SemVer/F321/full verification/sprint review/close remain unwaived.

## Smells, nitpicks and handback

New smells: 0. New nitpicks: 0. No additional semantic defect was identified in the exact-key numeric rule, live parser/error/occurrence boundary, conditional .ok() consumer, optional decline or disclosed work/retention limits. D1 remains the new bounded contract repair before changed independent reassessment.

Whole-plan closure remains BLOCKED. This review issues no approval, implementation lease, application or execution authority. END and return the sole report writer lease to Root. No remediation or confirmation pass belongs to this audit.
