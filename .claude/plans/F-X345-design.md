# F-X345, Write ruby base and annotation in Markdown

**Status**: draft
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X337, F-X358
**Test gate**: regression

Normal design by Codex INT, after reading the custody F345 HANDOVER and actual source. The private draft phase made no product, prototype, Cargo, target or canonical status change. The INT now adopts this canonical draft, without approval. F358 has an unapproved representation/default checkpoint, not an approved provider contract. This draft cannot be approved or claimed before its provider contract closes. A different actual agent must independently review it.

## Problem

Historical Native authoring writes LBASER for a ruby whose base is BASE and annotation is omitted. Schema-valid run-owned import writes LR and has no typed ruby under the current incorrect core representation. Custody s961-f345-feasibility-1/run.log retains both actual observations. These are two distinct failures. F358 owns actual run parentage, required properties, base projection and editing. F345 consumes the actual corrected typed owner and adds a readable annotation to Markdown. It must not hide a core import repair inside an exporter or claim the old schema-valid base-loss fix as its own.

Current Markdown has no ruby dispatch. Its complete RunContent match in reference_text and ordinary collect_run_pieces and the wildcard early code branch all need a disposition when F358 adds RunContent::Ruby. The accepted paragraph projection must retain actual ruby ownership instead of flattening away its annotation.

## Spec reference

- HLD14 F-X345, base-plus-annotation CommonMark output, pinned pulldown-cmark/cmark-gfm neighbors and actual F337/F358 dependencies.
- HLD10 Word Markdown conversion around5254-5298, visible text, literal escaping, emphasis/code/hyperlink behavior and line/heading/table normalization.
- HLD04 ruby publication and actual source preservation. F358 must correct the current paragraph-owned representation before this consumer is implemented.
- F337 approved contract and actual LOCAL checkpoint2b941326, separate physical code-run boundaries and both-reader exact character expectations.
- F358 private CANDIDATE-CHECKPOINT.md, exact proposed RunContent::Ruby(CT_Ruby) and CT_Ruby.base_runs, physical outer run coordinate and supported imported-raw boundary. This is research, not an approved API.

## Dependency readiness

F337 is genuinely LOCALdone. F358 is pending, unapproved and unimplemented. This draft uses its proposed owned base_runs plus ruby_text model only. Before F345 approval, reconcile the actual approved representation, accepted projection and public edit factories. Before claim, both providers must be actually complete with required integrated ancestry. Do not apply an old full lower text.rs or invent the proposed Ruby variant locally to bypass this dependency.

F349's pending field projection/Markdown code work is neighboring source, not an approved prerequisite here. At claim compare actual content/field preparation and compose shared emitter changes by intent. This story must correctly emit an admitted ruby's own cached-field text on its existing accepted model path, while retaining separately registered unrelated F349 losses as explicit controls. Add a formal dependency only if actual shared-provider analysis requires one, through INT metadata before claim, never by silently narrowing ruby acceptance.

## Approach

Edit existing crates/rdocx-html/src/markdown.rs and tests in its existing module and existing Native regression entrypoint. No new public API, file, module, trait, generic, dependency or feature. Product scope is Markdown only. F358 owns core schema, HTML ruby representation, plain text and editing/layout/defaults.

Adopt a literal reading form: BASE followed by one ASCII space and parenthesized ANNOTATION. The plain example is BASE (READING). Empty annotation emits BASE alone, with no separator or parentheses. Empty visible base with a nonempty annotation emits (READING), without a fabricated leading space. Both empty emit nothing. The annotation's actual whitespace is not trimmed by this ruby projection. Existing enclosing heading/table/code normalization still applies and is tested separately. These are visible reading delimiters, not native ruby layout or an HTML ruby promise.

Use the current concrete formatted-piece pipeline. Emit actual accepted base runs once, in their owned order, then the separator/opening parenthesis, actual accepted annotation runs once, then closing parenthesis. Preserve actual inner run marks over inherited outer marks under the existing overlay rules. Delimiters inherit the outer ruby run's ordinary marks. Do not flatten base/annotation into one Markdown string that loses differing formatting, and do not reuse paragraph flat base_start/base_end indices removed by F358.

Adapt the existing substantive collect_run_pieces to accept concrete inherited Marks if needed, passing default marks from current ordinary callers and actual outer marks for ruby child runs. This changes one real policy owner rather than adding a forwarding wrapper. Keep distinct physical child-code run boundaries as F337 requires. An outer run in the code style still emits one code span for its physical content, including the ruby reading form. Its projection uses existing code rules for tabs, breaks, specials and cached display, rather than feeding escaped Markdown back into code. Ordinary ruby child code runs retain their own code semantics. Exact code/source-kind and field-cache controls must prove this design before approval.

Update reference_text and bounded reference_ahead to see the same actually emitted ruby reading form. An ampersand before, within or after the base/annotation must not accidentally create an entity across an item boundary. Keep REFERENCE_REACH bounded and actual source traversal accounted, without building unrelated paragraph text repeatedly. Ordinary emission uses push_escaped_text for literal content and the existing image/link/mark paths, never raw unescaped annotation HTML. The reading parentheses cannot authorize a link destination, raw tag, image or new container from input text.

Do not duplicate annotation in accepted_view_with_field_owners, hyperlink segments, related stories or alias projections. Use the actual accepted F358 Ruby owner once. Imported raw/unsupported ruby stays under F358's preservation boundary and is not parsed again by this Markdown consumer. Do not traverse an opaque raw subtree to recover annotation text outside that contract.

## Consumer map

| Consumer | Existing operation and ownership | Required lifecycle evidence |
|---|---|---|
| Native | Document::to_markdown(&self)->String and to_markdown_with_diagnostics(&self)->(String,Vec<String>) | Current authored/imported owner, mutate, save/reopen, unchanged diagnostics except existing chart policy |
| Lower exporter | to_markdown and to_markdown_with_charts through HtmlInput | Same typed base/annotation source as Native, no duplicate flat runs |
| Formatted pieces | Ordinary run, outer code early branch, field display and reference lookahead | Exact text/marks/order and source-kind semantics, A1-A6 |
| Containers | Paragraph, heading, list/quote, body table cell and admitted nested accepted owners | Existing paragraph/cell and one_line policies, A4/A7 |
| Python/CLI | Existing Word Markdown export delegation | Final installed same-input qualification, no new method/option |
| HTML/plain text/layout | Existing distinct consumers, owned by provider or unchanged | No F345 annotation insertion or geometry changes outside Markdown |

## Behavior contracts and evidence

| Contract | Required behavior | Evidence and limit |
|---|---|---|
| Reading notation | BASE (READING), absent annotation suppresses delimiters, empty base has no leading spacer | INT recommendation, no prototype/judge outcome yet |
| Ownership | Actual owned base/rt runs once and physical source order | Current loss proven historically, F358 approved model/projection pending |
| Mark/code/literal policy | Current mark overlays, separate source code boundaries, exact escaped text and code normalization | Actual current emitter inspected, representative Ruby branch unbuilt |
| Imported preservation | Supported typed ruby emitted, unsupported opaque ruby left to provider boundary | No new raw XML admission or schema/native proof |
| Publication state | Read current actual model, no stale cached projection or mutation from export | No new cache, actual mutation/read/reopen test pending |

## Acceptance criteria

A1 Actual F358 Native add_ruby and schema-valid imported run-owned Ruby produce exact visible base plus annotation, once, in reading order. For surrounding L/R, plain BASE/READING gives LBASE (READING)R. Current core base loss is attributed to F358. Provider Base without only F345 annotation logic must compile and fail the annotation assertion, then fixed passes the identical assertion.

A2 Mixed outer run L/Ruby1/M/Ruby2/R and multiple base/annotation runs preserve physical order, each annotation once, no old flat-range duplicate. Empty annotation/base/both and whitespace-only content use the declared notation and existing container normalization. Two neighboring ruby owners never share an annotation accidentally.

A3 All existing applicable F335 fourteen neighbor-space vectors and punctuation classes, ordinary/bold/italic/bold-italic/strike/code, empty inline owners and hyperlinks. Both judges must agree on expected visible text and marks, with exact tabs and line tokens kept separately from whitespace-normalized comparisons. No raw HTML ruby fallback is introduced.

A4 Code outer run, code base/annotation child, literal backticks/brackets/ampersand/entity-looking sequences/raw-tag text, Unicode and specials. Escaping and source kind remain correct before/inside/after Ruby. Existing field cached display in admitted Ruby children stays visible through its actual provider projection. No code-path wildcard silently drops Ruby or field text.

A5 Literal boundary adversaries include ampersand before Ruby, annotation beginning a named/numeric reference continuation, trailing ampersand and following ordinary run, marker punctuation split between base/annotation, link label and link-adjacent punctuation. Expected original characters and annotation notation remain literal in both readers, with no generated link/image/raw HTML.

A6 Fresh output after actual approved Ruby mutable annotation/property/base edits, including checked child base replacement/split, and held fresh Native handles plus save/reopen. Export is read-only and has no persistent ruby cache. Invalid provider edit leaves document unchanged and export agrees with the prior value. Do not invent a Ruby mutation API before F358 approval.

A7 Paragraph, heading1..6, quote/list and table cells use the existing container transformations. Breaks and tabs follow current Word Markdown policy, including exact br where one_line already writes it. No promise of Markdown reimport preserving native Ruby geometry or creating a Ruby node. Literal base/annotation remains readable after ordinary Markdown import where its existing scope permits, without making F344/F351 implementation prerequisites implicitly.

A8 Existing non-Ruby F335/F337 expectations and seven sample exports remain unchanged, with applicability checked by source. Current typed Ruby sample output changes, if any, must be enumerated from actual provider source before commit. No speculative baseline repin or claim that native render geometry changed through this exporter. Final binding, hash and three-host compatibility remain due.

## Test matrix

| Combination | Decisive assertion | Wrong implementation rejected |
|---|---|---|
| Authored/imported, simple/mixed/multiple owner | A1/A2 exact sequence and multiplicity | Annotation omission, old flat-range duplicate |
| Fourteen neighbor-space vectors and marks | A3 both reader semantics | Raw concatenation causing emphasis/link activation |
| Outer/inner code, literal/field/special content | A4 exact chars and code tokens | Early return omission or double escaping |
| Cross-boundary ampersands and markup punctuation | A5 literal text and no new semantic node | Stale/inconsistent reference lookahead |
| Actual child edit/split, fresh and reopened output | A6 | Snapshot projection or wrong physical owner |
| Heading/list/quote/table | A7 | Paragraph-only annotation or container-normalization bypass |

## Test plan

Design prototype remains unperformed, blocked on a concrete approved F358 model and a source lease. Do not pretend that a hand-built new enum on today's core proves final provider composition. Once approved provider prototypes exist, qualify a fresh private current composition with its own tree/target and exact guarded source, actual callsites and both judges. All public operations must be callable using actual approved signatures before contract approval.

Implementation tests belong in the existing Markdown module and Native regression entrypoint, no new test binary. At actual claim add assertions first and run unchanged provider Base semantic RED. Fixed GREEN must use the same assertions and exact artifact/input guards. Preserve already-passing base projection, ordinary code and literal controls as controls. Add no new tests for the unchanged layout implementation.

Pinned judges are pulldown-cmark0.13.6 and cmark-gfm0.29.0.gfm.13 via cmarkgfm2025.10.22, tables/strike/raw HTML kept. Authenticate versions/artifacts before actual execution. Compare explicit base/annotation text and formatted tokens against independently specified source expectations, not importer output as its own oracle. Original F335 whitespace-blind judgment alone cannot prove tabs/breaks. No reader run is claimed here.

Required precise mutants: drop annotation, drop base, emit annotation twice, restore old paragraph span addressing, omit Ruby from outer code projection, omit Ruby from reference lookahead, treat literal annotation as raw Markdown/HTML, merge separate physical code child owners, lose inherited or explicit child marks, stale snapshot after edit, and emit delimiters for empty annotation. Each must compile and fail a concrete named assertion or judge vector. Retain exact restored sources and fixed rerun. A fixture that the provider does not admit is not a semantic kill.

Earned local checks are Ruby assertions, affected F337 exact code boundary guards, source-applicable F335 focused neighbor controls, both readers, formatting, strict changed-crate Clippy, prose/adapters and independent microscope. Final integrated whole/lower/Native/Python/CLI/hash/risk/three-host gates run once on the union. No native Word, geometry, timing/RSS or external layout claim follows from Markdown success.

## HLD impact

- docs/hld/10-bindings-spec.md Word Markdown paragraph: document the literal base plus parenthesized annotation, empty cases, current formatting/code/container/literal policy and unchanged non-Markdown projection boundaries.

F358 owns HLD04 actual schema/representation/default changes. F345 does not duplicate or reverse that provider contract. If prototype reveals an additional required HLD intent change, revise this file list before implementation.

## Risk routing

Shared semantic behavior: Native/lower/Python/CLI delegate to one emitter, compare the same owned Ruby through source, accepted projection, output and reopen. Parser/serializer output: both actual pinned readers, literal markup/entity boundary and retained unsupported owners. Cached read projection: actual annotation/base fact-changing edits and current physical owner, no persistent exporter cache. Public behavior: intentional Ruby output correction with no new signature, actual sample delta inventory and final compatibility union. No layout/font/unit/crate-edge/module/trait/generic/feature change in this consumer.

## Hash harness

Expected unchanged only if the actual provider's harness samples contain no emitted Ruby. Check generate_all_samples and actual produced model before adopting that expectation. If an existing Ruby sample changes, state its exact output delta separately and review it. The49entry baseline is never re-recorded. No new harness execution or result is claimed by this design. F358's declared newly visible/required-property deltas remain its own behavior commit.

## Implementation checklist

- [ ] Close actual F358 representation/projection/API contract, reconcile this draft and obtain different-agent review/INT approval.
- [ ] Claim only after actual F337/F358 completion, re-pin source/config/callers and use exclusive own target.
- [ ] Actual provider-Base semantic RED and fixed GREEN, no missing API or core import failure called F345 RED.
- [ ] Base/annotation/code/reference/literal/container and current mutable/reopened assertions, both real judges.
- [ ] Exact meaningful mutants, source restoration and source-applicable existing controls.
- [ ] Listed HLD10 edit, scoped checks and independent microscope until0defects0smells0nitpicks.
- [ ] Workflow prepare/integrate, final union and delivery records remain pending.

## Contract closure

The reading notation and existing consumer list are concrete recommendations. The actual callable F358 provider shape, accepted projection and factories are not yet approved, so this is deliberately not approval-ready. No modified source, test-only new enum, compiled prototype, judge vector or shipping gate is supplied by this draft. Old Native authoring and imported schema failure remain precisely attributed. No new outside finding is asserted.

## Open questions

| ID | Scope | Recommendation and adopted direction | Status |
|---|---|---|---|
| Q-F345-1 | Visible annotation notation | Literal base plus ASCII space and parenthesized annotation, not raw ruby HTML. Empty annotation emits no added punctuation | INT recommendation adopted under standing user instruction, actual judges/prototype pending |
| Q-F345-2 | Marks and code | Preserve actual child marks over outer marks, keep physical code boundaries and outer-code reading form | Concrete recommendation, prove current provider projection before approval |
| Q-F345-3 | Core imports and geometry | Consume F358, never repair core owner/default/layout here or promote its base fix as F345 evidence | Actual dependency remains binding |
| Q-F345-4 | Sample deltas | Inspect actual provider samples, enumerate any Ruby export delta, never re-record49baseline | Unverified implementation/final inventory |

No user question or self-review is requested. The independent reviewer must be a different actual agent. No product source slot is held by this draft.
