# F-X289 simple-heading TOC support contract review, pass 1

Independent reviewer: s96_parallel_readiness. Proposal author: cell_picture_review.

Verdict: 2 defects, 0 smells, 0 nits in the unselected support-contract candidate. These are concrete predicate/error closure gaps before adoption. They are not executed product failures, a waiver or permission to patch source. Root has not adopted a production amendment.

## Actual scope and authentication

Read the complete `/private/tmp/s961-f289-simple-heading-toc-support-proposal-1/REPORT.md`, SHA08f2f76ebf6bca8a43516f4597652b0374116b8a882643ddc5a201de5230fbc2, and manifest SHAebc83fb4e1c34b159be8225369f5759b30cc1f274d1b6fcd865bffcc9548306b. Both members match. All current source pins and every exact selected ZIP/member hash match SOURCE_PINS.json. Read the complete approved F289 plan, current F289 progress, previous operation-policy report and the relevant actual field scanner, diagnostic, simple-span, boundary-edit, namespace, staged reopen and Native/Python/CLI callers. No source, plan, fixture or canonical record changed. No build, import, generator, operation, Word action, render or measurement ran. Only this private review was written.

The proposal is a deliberate new output behavior on the original input passed to rebuild_toc. Conversion on an unpublished product candidate is distinct from converting the test fixture or substituting the separate public complex inputs. The approved F289 contract remains qualification-first at plan38 to40. Its exact source identities and Q-S961-04 are retained at plan264 to267 and310 to312. Ownership/adoption of this new production scope remains explicit pending work in proposal103, not an existing authorization inferred from the user keeping the four inputs.

## D289-S1: whitespace eligibility does not close the exact single-root reuse precondition

Locations: proposal REPORT.md42,62,64 and70. Current source: `crates/rdocx/src/field.rs:11818`, `:12172`, `:12190` and `:3578`.

The proposed supported shell allows its sole field after optional pPr and ordinary whitespace. It says the edit replaces only the full simple-field span, retaining the paragraph/property bytes, then relies on the now-empty complex result to use the existing single-root branch. That branch also requires exact byte adjacency: begin.content_start must equal span.begin_run_start at12172. toc_paragraph_insertions puts content_start immediately after pPr, without advancing through following XML whitespace. Preserving whitespace before the field therefore leaves those offsets unequal. Empty result content and blocks_replacement=false do not repair this missing precondition.

Concrete source-derived discriminator:

```xml
<w:p><w:pPr><w:spacing w:after="0"/></w:pPr>
  <w:fldSimple w:instr='TOC \o "1-3" \h \z'><w:r><w:t>STORED</w:t></w:r></w:fldSimple></w:p>
```

Under the stated ordinary-whitespace wording, this has the finite direct owner/cache/instruction. An edit confined to fldSimple keeps the newline/two spaces before the generated begin. merge_begin is false, the single-root helper returns None at12190, and the generic path reaches the same-paragraph refusal at3578. This is a source-path counterexample, not a performed factory or observed failure. The four exact selected inputs have adjacent factory spelling, so this finding does not claim that their own offsets fail.

Before adoption, close the support predicate on the actual offset invariant. Either explicitly decline before conversion when content_start differs from the simple owner start, retaining the old cache/diagnostic, or specify and prove a source-preserving whitespace composition which satisfies the existing boundary contract. Do not silently remove outside-owned whitespace or add permanent boundary paragraphs. Add an adjacent positive and whitespace-prefix discriminator with the chosen behavior. The general word reusable in42 is not an exact replacement for this extra condition.

## D289-S2: fallible eligibility helpers do not yet distinguish unsupported duplicates from operation errors

Locations: proposal REPORT.md42,45,48,62 and101. Current source: `crates/rdocx/src/field.rs:3396`, `:3398`, `:12344`, `:12526` and `:12555`. Existing admission witness: `crates/rdocx/tests/regression_test.rs:10243` and `:401906`.

The proposed boundary says duplicate/unproved paragraph properties decline the extension and preserve the old simple cache. It also directs reuse of toc_fragment_scan. That helper returns Err for a duplicate qualified paragraph property at12526 to12530, and for duplicate/missing owned style values in the same path. These errors occur during the NEW eligibility check, not in the old mandatory scans. For a simple-only document the old operation returns the retained diagnostic at3398 before ever calling this fragment scanner.

An otherwise eligible simple explicit-o owner with two pStyle children is a concrete boundary case. The actual existing regression constructs duplicate pStyle source through Document::from_bytes using document_with_field_parts at10243, and reaches this fragment-scanner error on the complex rebuild at401906. Thus duplicate property source is not categorically rejected by opening or the ordinary namespace scan. Replacing that complex field with the proposed standalone simple field gives a source-derived out-of-domain case: the old simple path retains its cache, while blindly propagating the reused fragment helper's error would create a new refusal. No such changed fixture was executed in this review.

Close the actual eligibility/error partition before adopting the contract. Name how duplicate/unsupported shell/property/cache facts are detected as None before calling fallible deeper helpers, or give a precise classification of only the NEW eligibility outcomes. Preserve every original preflight error and the actual downstream style/Source/resource/bookmark/serialization error after positive support. A broad catch-all Err-to-None is also forbidden, as proposal48 correctly says. The current Result<Option<FieldSourceEdit>> signature alone does not define that partition. A duplicate-property retention control beside a valid direct owner, plus a genuine old mandatory-failure/first-error control, is the minimum different discriminator.

## Other assessed categories

| Aspect | Assessment at this source-only cutoff |
|---|---|
| Original scanner order | 0 additional findings. Proposal40 explicitly preserves clone, package preparation, existing Toc scan and existing simple diagnostic scan before the new branch. Current field.rs3389 to3397 is the actual order. Mixed/multiple accepted owners keep the original path. D289-S2 concerns only the additional eligibility work afterward. |
| Namespace envelope | 0 additional findings. Proposal64 requires local Word declarations on generated runs, exact decoded instruction escaping and no root-scope overwrite. Existing generated conversion at field.rs28031 supplies a concrete precedent. Existing entry_boundary_toc_edits at12257 to12320 closes generated and moved retained fragments under their actual scopes, including final roots. q/default/foreign-w/local-scope controls still need real execution. No broad namespace-policy change follows. |
| Owned cache removal | 0 additional findings in the declared scope. The new explicit rebuild may discard only positively proven ordinary cache runs. Marker/revision/field/link/drawing/foreign/control/comment/PI payloads are excluded at proposal45. The containing source is not replaced by a fresh model or second TOC. Existing style/tab entry facts remain pipeline-owned, while other paragraph particles stay raw. Conversion-stage pPr retention must not be misreported as byte-identical final pPr after intentional style/tab overlay. |
| Empty boundary composition | Removing the plain cache before expansion addresses the known nonempty single-paragraph refusal. The actual four have the stated direct pPr/fldSimple spelling and fit the proposed cache shape. D289-S1 is the remaining broader predicate gap. Exact zero/one/many output topology, child order and repeat rebuilding remain execution debt, not proof from helper names. |
| Instruction and imported retention | 0 additional findings. Existing Field/evaluator rules recognize o/h/z, while the new predicate requires one explicit o and at most one h/z and rejects the other selector families. Standalone argument-free TOC and the mixed simple/unsupported-complex regressions at12443 and12487 stay outside the new domain. No ordinary save/layout/update_fields normalization is licensed. |
| Public API and publication | 0 additional findings. Existing Native rebuild_toc, Python16963 and CLI commands2098 share the same operation/report. Python changed/no-change publication and actual held/fresh behavior are retained, not guessed universally stale. CLI successful-save controls use an independent no-action baseline of the same raw input/target stage. No new API, argument, return type, WASM surface or fixture pre-conversion is proposed. |
| Exact source/native qualification | 0 additional findings. The original four hashes are unchanged. Required entry sets remain2/2/3/2, with literal cell 10 only in merge0/styled1. Actual qualified bookmark targets, physical pages, formatted labels, save/reopen/repeat and original-input Word/native/schema/font/occurrence evidence remain required. Source heading candidates, old exit0 results and separate complex-input observations cannot supply those passes. |

The predicate must be source/shape based rather than keyed to these hashes or STORED text. Its exact cache attribute/property grammar must be adopted and implemented with qualified names and duplicate checks, not inferred from typed projection dropping unknown data. The proposal already requires those constraints. D289-S1 and D289-S2 identify concrete currently missing parts of that closure rather than a new general simple-field matrix.

## Handback and unchanged obligations

Resolve the two predicate/error gaps in a distinct author phase. Retain this proposal, review and all old0-entry/0-bookmark outcomes. Root must then adopt a precise owner/scope/HLD contract before any production work. This review does not reopen completed F273/F278, register a story or request a new user policy answer.

No current source implementation, baseline delta or native result is approved. The exact four remain required within the selected45 contract and independent21 obligations. All unchanged geometry/font thresholds, source freshness, alias/opaque/first-error/atomicity/lifetime and full schema/native/typing/hash/package/WASM riders remain pending. This review ends with this file.
