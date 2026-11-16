# F-X352, Render nested template ranges with an empty inner array

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X339
**Test gate**: regression

Normal design by Codex INT. No per-story custody HANDOVER exists. Read the completed F339 contract pass1 and current F339 revision2 draft as retained evidence. The private draft phase made no source, prototype, Cargo, target or canonical status write. The INT now adopts this canonical draft, without approval. This is an incomplete design contract, with concrete acceptance and a named unresolved replay boundary. A different actual agent must independently review it.

## Problem

Independent F339 contract pass1 G10c reports document fragment main body is empty on both Base and the rejected F339 revision1 composition, unchanged input. The outer range contains only an inner range, data groups A/items[] and B/items[b1]. G10d adds outer group.name content and renders3 with A/B/b1. G10e adds notes and has a separate F339 scope-policy outcome. Preserve these exact attributions. None is a new current-source F352 execution or a successful repaired case.

An evaluated empty iteration is a normal template result. It must contribute no blocks or scalars, while another outer iteration still contributes its actual inner content. Do not convert an internal empty-fragment assumption into an error for a valid evaluated template, insert dummy visible content, drop later nonempty items or weaken malformed input validation.

## Spec reference

- HLD14 F-X352 and Q-S961-INT-64, nested empty inner range, all routes, body/row/cell and malformed-template control.
- HLD10 Native template grammar around2908-2948, lexical scope, zero iterations, checked owners, counts, formatter context and staged publication.
- HLD04 versioned template fragment publication around2230-2254, actual copied identity/part ownership and single candidate commit.
- F339 current revision2 draft, A6/A15/A17/A19/A20/A21 and common structural drain, actual note allocation/context and retained originals/orphans. The provider is unapproved and unimplemented.
- .claude/reviews/F-X339-design-contract-pass-1.md:78-85 and219, retained G10c/d/e observation provenance and registered outside finding.

## Dependency readiness

F339 is a canonical draft, with unresolved per-reference graph/source/late-producer proof. F352 may be drafted against its proposed contract, but cannot be approved before the provider contract is independently closed or claimed before actual provider completion. F339 must not depend on F352, which would create a cycle. Keep its known G10c refusal as an explicit outside control until this consumer lands.

The proposed common F339 drain can change execution and replay data. At approval reconcile the actual approved types and exact empty/nonempty boundary. At claim authenticate actual integrated F339 and transitive provider ancestry, not a rejected F333/F339 prototype or an old full-file replacement. No new Source API is justified here.

## Current source trace and evidence limits

Current template.rs:1961-2042 skips a Repeat only when source_range itself is empty or an immediate copy vector is empty. A copy containing a nested Repeat with zero emitted iterations need not have an empty execution vector. The importer is called before that nested replay finishes. These facts identify a candidate mismatch, not a proven current failing call stack.

Native document.rs:16179 and16238 require a first direct main-body item in the byte and scoped authoritative fragment producers. The omitted-fragment path at41499 makes the same assumption. General fragment callers can legitimately require nonempty input, so removing those checks globally is not authorized. An actual scoped/no-scope trace must identify which call first mistakes a semantically empty evaluated result for malformed input, including any omission/preparation stage, before choosing the narrow repair.

The original deleted G carrier is not recovered. Current F339 retains49 observation pairs and the historical G10c/d/e attribution, not a new identical runtime reproduction. No library, compiler, target or product probe has been used for this draft. The missing current/provider trace is an explicit design blocker, not an excuse to claim a guessed repair works.

## Approach

Shipping changes, if needed, stay in existing template.rs/document.rs and the existing regression entrypoint. A narrowly necessary existing field.rs importer adaptation must be identified and added to the exact approved checklist before implementation. No public API, module, file, crate, trait, generic, feature or quota.

Represent zero emitted content through the existing evaluated block/copy data and checked owner correspondence. Do not infer semantic emptiness from raw XML length, whitespace, an absent first paragraph alone, a missing package part or an error string. A nested execution vector with an empty Repeat is not itself a malformed program. Preserve the actual lexical scope and sibling order when deciding what it emits.

The preferred narrow fix skips the particular fragment import/publication only after validated execution proves that this selected copy emits no actual block or retained content. Preserve relevant candidate bookkeeping and actual already-created companion allocations under F339. An empty selected child does not suppress an outer sibling scalar, a later nonempty outer iteration or a retained note callback. Do not rerun user callbacks while probing emptiness. An emitted scalar whose value is empty still follows its existing count/formatter contract, rather than becoming a zero-iteration omission.

Unknown/preserved XML, nonempty wrapper metadata, an actual section boundary, shape relationships and related physical owners are not empty merely because visible text is empty. Their existing retained-source publication path remains. Keep a section-inclusive operation's required section and existing zero-row/zero-cell behavior. Never silently manufacture invalid empty tables/rows/cells or drop a containing table to avoid an internal error. Prototype must pin the actual existing direct-empty-loop placement policy and apply it consistently to the nested equivalent before approval.

If the first failing path truly requires carrying a validated empty body through a helper, add a narrow private actual-template boundary to that existing helper and both byte/scoped callers, with explicit genuine malformed/source controls. Do not add a bool that merely disables validation, an error-catching fallback or a forwarding wrapper. The actual callable private signature and exact validation/side-effect point remain unresolved until the required trace. This draft cannot be approved by selecting this alternative in prose alone.

Retain operation-bound actual Source and F362 inventory qualification through a skipped or empty selection. Do not call source_part again to manufacture Original input, clear sticky refusal, mint copy credit for a non-copy or suppress charges for actual nonempty emissions. No allowance increase or blanket Field exemption. Every real companion/body copy still has its normal allocation and provenance.

## Consumer map

| Consumer | Existing surface/owner | Required evidence |
|---|---|---|
| Native versioned | render_template_versioned(data,1) and its shared replay | Minimal nested body,0/1/many and sibling order |
| Native legacy/loop-only | Existing render_template and admitted loop-only final-section route | Same admitted nested output/count, no grammar expansion |
| Formatter | Existing render_template_with_formatter | Existing mutable carrier, exact emitted count/location/order, no callback for skipped iteration |
| Physical nested owners | Body, existing row/cell programs and admitted checked text boxes/related programs | Use actual existing owner hierarchy and direct-zero equivalent policy, no cross-owner markers |
| Note/story allocation | Actual F339 trace/context/drain and retained-note policy | No lost late/orphan contexts or duplicate allocations |
| Python | Existing Document.render_template(data,grammar_version=...) | Final same Native semantics and atomic publication |
| CLI/WASM | No template entrypoint introduced | No new exposure |

## Behavior contracts and evidence

| Contract | Required result | Evidence status |
|---|---|---|
| Mixed empty/nonempty | A/items[], B/items[b1] yields only b1, count1 in the minimal scalar-only inner fixture | Historical G10c refuses, current/provider proof pending |
| Outer content | Outer group.name plus same inner fixture yields A/B/b1, count3 | Historical G10d success retained, revised current control pending |
| All/outer empty | No inner output and zero scalar count, retain existing valid document/section envelope | New calculated expectations, no execution |
| Empty scalar versus empty loop | Emitted empty scalar counted/formatted, skipped iteration not counted | Existing formatter policy, direct/nested comparison pending |
| Companion retention | Keep actual F339 normal notes/contexts even if header/body disappears under its policy | Provider contract/prototype incomplete, no invented counts |
| Malformed/refusal | Bad markers, wrong types, missing active path and source mismatch keep named atomic refusal | Actual current/provider controls pending |

## Acceptance criteria

A1 Reconstruct the exact minimal G10c shape, groups A/items[] then B/items[b1], inner item scalar only. Actual provider-Base compiles and produces the registered error with unchanged input. Fixed yields one inner value b1/count1, no active markers, save/reopen agrees. Also reverse the outer data order to reject first-item-only shortcuts.

A2 Zero outer items, one empty inner, all empty inners, empty between two nonempty siblings, and0/1/3inner items preserve order and exact counts. An empty-valued emitted inner scalar still counts and reaches the formatter, distinctly from zero inner items. No dummy paragraph/text is inserted solely to appease a fragment helper.

A3 Retain G10d outer scalar and a plain outer paragraph control. Outer A/B scalars remain even when their inner loop is empty, exact count3 for the declared fixture. A parent with retained opaque content, a valid section boundary or a shape/reference-only owner must not be classified empty based on visible text.

A4 Existing versioned/legacy/formatter and admitted loop-only routes, body nested loops and checked row/cell programs. Pin the actual existing direct-empty-loop row/cell policy, then compare nested equivalent output and valid physical placement. Crossed markers/owners remain refused. Header/footer/text-box combinations are included only through their existing approved discovery, never a blanket new owner promise.

A5 Formatter payload/path/occurrence/location and count agree with emitted original scalar order. No callback for a skipped inner iteration, exactly one for a present empty scalar, and active missing-path/callback error preserves the original candidate/package/live handles. No dry-run callback and later replay duplication.

A6 Actual F339 composition with normal footnote/endnote references, retained originals/intermediates and actual late story allocations. Every real note context is bound once, existing retained/orphan callback policy survives. G10e's F339 repair remains its own evidence. Empty body logic must neither garbage-collect notes nor create companion copies for nonexistent content. Pin actual counts after approved provider trace, no invented old numbers.

A7 Malformed missing/extra/end markers, crossed owners, wrong array/scalar values and an active missing key retain their existing named errors and unchanged source. A deliberately malformed absent body/source is not accepted as an empty result. Whitespace/foreign raw bytes and invalid owner correspondence are not authorization to bypass validation.

A8 Scoped/unscoped actual execution paths, known Field Source, generated/raw/foreign/sticky controls and mixed empty/nonempty copies preserve existing authority and work. Only avoided production avoids work. No granted credit or fresh admission for skipped copies, real copies still pay and produce exact actual output.

A9 Repeat independent render from a fresh source, retry after refusal and fresh/save/reopened physical owners. No operation-local emptiness flag/context leaks. Python's actual binding is final integrated evidence, no native application/schema acceptance inferred merely from parsing. Current unrelated F329/F331/F339 expected vectors stay their approved values.

## Test matrix

| Combination | Wrong implementation rejected | Proving rows |
|---|---|---|
| Empty first/middle/last versus later nonempty | Stop after first empty or remove whole outer loop | A1/A2 |
| Outer scalar/plain/opaque/section/reference-only content | Visible-text or first-paragraph emptiness guess | A3 |
| Nested body/row/cell and direct-zero equivalents | Body-only or invalid empty container fix | A4 |
| Empty scalar, zero loop, active missing and formatter failure | Suppressed callback/count or dry-run user callback | A2/A5/A7 |
| Notes/late copied stories and source roles | Lost contexts, wrong credits, manufactured Original input | A6/A8 |
| Fresh/reopen/retry/three routes | State leak or route-local workaround | A4/A9 |

## Test plan

Design first needs an actual current/provider call trace for the earliest failing helper and a representative fixed proposal, under an explicit source lease and own target. Capture current source/config/actual artifacts and exact semantic outcomes, not just process0 from a print observer. Do not start Cargo or share an active writer target for this private draft. The actual approved F339 types and full context contract must be re-pinned before closure.

Implementation asserts these cases in existing integration_test.rs/regression_test.rs and existing template/document test modules. No new test binary. Actual claim-Base RED is the registered malformed-empty error on otherwise admitted nested input. a missing new helper or compile error is not RED. Fixed GREEN includes positive siblings and exact malformed refusal/source controls. Repeat only affected local checks when source changes, retain broad/final work once on the integrated union.

Meaningful mutants: restore immediate-vector-only empty check, skip entire parent on one empty child, drop later nonempty siblings, use rendered text emptiness, suppress emitted empty scalar callbacks, turn malformed missing-body into accepted empty, drop section/opaque payload, discard F339 orphan context, mint Source/copy credit on skip, and bypass real nonempty copy charge. Each needs a real named assertion/trace discriminator and exact source restore. If a proposed mutation is equivalent, state why and supply an actual discriminator for the promised invariant. No mutation executed here.

Scoped checks are the actual nested/zero/malformed/formatter/owner/source assertions, relevant existing template/provider controls, formatting/strict changed-crate Clippy/prose/adapters and independent microscope. Whole workspace, installed Python/CLI where applicable, hash49, binding/native/Word/risk/three-host qualification remains final union. No timing/RSS/Word acceptance from local semantic tests.

## HLD impact

- docs/hld/10-bindings-spec.md Native template paragraph: nested zero inner loops contribute no content or scalar occurrence, preserve actual outer siblings and present-empty-scalar formatter semantics, with the same checked owner/atomicity and existing direct-zero container policy.

HLD04 source/fragment authority is unchanged intent. If the actual narrow fix needs to change a general fragment admission promise, revise this contract and HLD impact before implementation, not by deleting the nonempty guard globally.

## Risk routing

Grammar/empty collections: zero/one/many and outer/inner mixed scopes, actual three routes and original error behavior. XML relocation: checked body/row/cell owner and existing empty container/schema policy, retained section/opaque/reference-only payload. Shared source/companion state: F339 actual traces/contexts and F362 bounded inventory carrier, no new authority or allowance. Cached/state behavior: no persistent emptiness cache, actual fresh/reopened/retry and held handle checks. No public signature, binding shape, unit, layout/font, crate edge, module, trait, generic or feature.

## Hash harness

Expected unchanged because the generator does not render these nested templates, subject to actual source search at implementation. No new hash execution or per-story whole qualification is claimed. Never re-record49baseline. Any unexplained actual final delta blocks acceptance.

## Implementation checklist

- [ ] Independently approved F339 contract, actual callable types and no dependency cycle.
- [ ] Actual first-empty-call trace, direct-zero placement policy and narrow validated-emission signature before design closure.
- [ ] Representative private actual-provider Base/fix and full source/side-effect proof, different-agent contract review and INT approval.
- [ ] Claim only after actual provider completion, own target and unchanged-source semantic RED.
- [ ] Mixed/zero/sibling/formatter/owner/companion/source/malformed/retry tests and precise restored mutants.
- [ ] Listed HLD10, scoped checks, independent microscope until0defects0smells0nitpicks, normal prepare/integrate.
- [ ] Final integrated qualification and ledgers remain pending.

## Contract closure

The intended public result and discriminating cases are concrete. Exact actual F339 provider types, earliest failing import/preparation boundary, a callable narrow empty-emission helper if needed, row/cell direct-zero policy and companion counts remain unverified. This is not approval-ready. Historical G10c/d/e are preserved, not relabelled as newly run. No Source exception, malformed-input support or outside finding is asserted by this draft.

## Open questions

| ID | Scope | Recommendation/status |
|---|---|---|
| Q-F352-1 | Empty result representation | Use validated actual execution and retained payload, skip only proved zero emission, preserve malformed refusal. INT adopts direction under standing ruling, exact trace/signature pending |
| Q-F352-2 | General fragment nonempty guard | Keep general callers unchanged, add a narrow real-template boundary only if actual trace proves needed. No bool validation bypass |
| Q-F352-3 | Rows/cells and companions | Preserve actual existing direct-zero physical policy and F339 retained contexts, pin exact outcomes before approval |
| Q-F352-4 | Evidence | Reconstruct and assert actual current/provider G10c and controls, never recover missing source by assertion or treat print exit0 as GREEN |

No new user question, approval, product source slot or independent self-review is requested.


## New actual current-worker reproduction, no provider completion

F338formal worker on originald106Base plus its exact coordinate repair supplies a new reached reproduction, remaining1packet495/43420b70, HNDe9ec391e. Root fully read and authenticated all495members. Boxed v1has actualDocument.from_bytes, qualified owner1/originalsnapshots8, five exact marker paragraphs and groups firstitems[] thenitems[b1]. Desiredb1/count1instead refuses document fragment main body is empty. Ordinary body v1/legacy observations independently give the same error. Boxedlegacy/formatter remain unreached. This is that worker's actual artifact, not a fresh canonical/provider-Base execution or an instrumented choice among three same-string sites.

The registered F352boundary now blocks F338A3without a waiver. F338preserves its dirty carried branch/target and releases Native source scheduling. This evidence does not approve F339orF352, remove F352's provider edge, permit a general nonempty-guard removal or infer every new field/related-owner state. F339still must not depend on F352. Its scope/drain and all transitive actual provider gates remain required before this design can be independently closed and implemented. New evidence narrows the future trace, with original failure artifacts and every desired success retained.
