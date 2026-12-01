# F-X405 Q1821 TOC parent contract review, pass 1

Verdict: changes required. Defects: 1, Q-S961-INT-1830 simple-path producer/typed-reader closure. Smells: 0. Nitpicks: 0. The main private graph and complex TOC transport are concrete, but two already selected simple-path readers and one fixed wrapper lack the same explicit policy.

This independent review assesses another author's prospective direction2 proposal. Only this report was written. No source, progress, canonical plan, Cargo, runtime, target, controller or remediation action was performed. No source grant or API availability is inferred.

## Authentication and actual scope

Read HANDOVER first, then complete proposal,31 signature rows,128 caller expressions and the29-function selected graph. Authenticated all six members of `.claude/scratch/F-X405-Q1821-TOC-parent-direction2-20261201/MANIFEST.json`, SHA-256 `8e4d5d2e78cc3f8670756f7a6f5f9f88fbfc4b56caecc8a5c4ba8ce50791f43e`, all direct pins and the preserved draft1. Current Root1106813-byte906dd successor retains the exact937603-byte1a042 authoring prefix.

Reauthenticated all191 immutable Source30 Rust inputs against their full roster. All31 current callable signatures match actual source types/operands, allowing whitespace, trailing commas and parameter-binding mut spelling. All128 actual call expressions match the pinned sources. These checks authenticate the finite current graph and arity facts, not the completeness of every substantive lower read inside a named node.

References below use original crate paths in frozen Source30 images. Historical ordinary typecheck and old-C9 PASS do not qualify this unimplemented TOC transport.

## D1, Q1830: real simple-span construction and simple-heading validation still have ordinary reads

The selected graph explicitly includes generated_simple_span. SIGNATURES gives it the new optional capture, and the caller table forwards that capture from both actual scan_dynamic_table_spans call sites. However its body policy is incomplete in `.claude/scratch/F-X405-Q1821-TOC-parent-direction2-20261201/PROPOSAL.md:25`: only typed SDT and parse_dynamic_toc_field fixed wrappers are selected as real accounted namespace producers. The former path's typed read and the latter complex parser's two paragraph reads are explicitly migrated at lines15 and17. The simple-span constructor's separate existing wrapper/read are omitted.

At `crates/rdocx/src/field.rs:45155`, generated_simple_span first performs the old namespace closure, which the proposal correctly contextualizes. It then emits a DIFFERENT fixed `<w:p xmlns:w="...main">` wrapper at `crates/rdocx/src/field.rs:45160` and calls ordinary CT_P::from_xml_fragment at line45163. That real typed parse creates the Field later stored in span.simple_field. Its own fixed namespace push and contextual paragraph-reader choice are not closed merely by forwarding the parent into the earlier namespace helper.

The later clone-only return at `crates/rdocx/src/field.rs:16786` is a distinct valid fast path. Preserving that clone branch does not waive the already reached scanner wrapper and typed parse that constructed its simple_field. The scanner calls this constructor for actual Start/Empty simple owners at `crates/rdocx/src/field.rs:15357` and line15438. Early non-Word, invalid-parent and absent-paragraph refusals remain before this real producer. No unconditional parser or invoice belongs above them.

The related positive simple-heading conversion path also contains an unclosed actual typed read. After source grammar/shape guards, it contextualizes the real paragraph fragment at `crates/rdocx/src/field.rs:15686`, then validates that paragraph with ordinary CT_P::from_xml_fragment at line15691. PROPOSAL.md:29 migrates five CT_Document validations in the outer rebuild, not this earlier CT_P validation. The main graph records simple_heading_toc_edit as a node and its namespace helper edge, but no explicit same-parent lower-reader disposition closes this read.

Required correction: specify actual Some/None behavior for both existing paragraph validations and the third fixed paragraph wrapper in generated_simple_span. Reuse existing CT_P::from_xml_fragment_with_body_work under Some on the SAME actual bytes and old read positions. Keep ordinary None adapters and errors. Bill the real fixed namespace attribute through the existing checked BytesStart producer before its actual wrapper insertion, with exact old bytes and explicit failure order. Retain standalone validation, model extraction, bibliography fallback, clone-only branch, old false/Err distinctions and all actual read counts. Do not delete an earlier parse, substitute cached typed Fields, infer Source from equality, add a root or change namespace eligibility.

Meaningful controls must first reach an actual simple owner through both scanner shapes, observe real wrapper and typed input work, and later demonstrate that the clone-only parse_dynamic_toc_field branch itself adds no read or namespace output. A positive simple-heading case must separately visit its old paragraph validation. Some/None parity, earlier malformed source versus sticky refusal, actual successful prefix and no receiver install on refusal are distinct requirements. No runtime failure, numeric exhaustion amount or semantic RED is claimed here.

This is one coherent simple-path continuation defect under registered Q1830. It does not duplicate the original complex typed-SDT/instruction work or require a new public API.

## Remaining assessed graph and producer policy

The original FieldStories root and mandatory in-method owner remain live through project/rebuild. Private optional transport reaches dynamic SDT scans, bookmarks, physical indexes, namespace overlays and ordinary/test callers. The seven-argument validate_dynamic_content_control grouping retains the same two mutable classification outputs in one tuple plus capture. All six real helper calls are named. No trait, generic carrier, public input or callback is introduced.

The complex parse_dynamic_toc_field policy correctly preserves simple_field cloning before any new read/check. On the complex path it retains actual inherited source construction, standalone paragraph validation and consumed Event::Start parser role with their existing contextual siblings. No root declarations are transplanted into a consumed-start role, and no Reader is removed, repeated or rewound. Existing false typed-SDT classification catches remain in place and sticky Body refusal cannot become root success.

Manual inherited namespace producers preserve old root/attribute validation, binding order, xml/local skips, one preescaping result, delimiters and lexical output. Their actual checked attribute carrier bytes replace the old output bytes, rather than a discarded dummy push followed by regeneration. Failed attributes remain absent, earlier caller append/work prefixes remain, and zero-insertion success checks refusal only after old validation. None preserves old behavior without new checks or acquisition. The two named complex/SDT wrappers are actual producers under the same rule, subject to the omitted simple wrapper in D1.

The selected raw root-declaration common core retains one old algorithm and the real ordinary facade. Its three TOC callers use Some at the actual splice. Already-present/missing bindings, ranking, root guarantees, old raw values and errors remain. Separately registered Q1826 main/w14 publisher work is neither silently implemented nor duplicated. Any later shared-core decision must reconcile before source application.

## Reopen, style, layout, lifetimes and errors

The five outer CT_Document validations and five already-prepared reopens are concretely selected with the same parent at their old points. Existing reopen_prepared_staged_with_limits_in is the substantive endpoint, with UNBOUNDED and Some(parent), not an extra preparation pass. Old primary/reference status and error policy, receiver/source/package/bookmark custody and actual intermediate result checks are retained.

The exact style flush uses flush_to_package_in(None,None,Some(body_work)). Its existing TemplateMainWriter and SavePartReadReceipts operands are both retained as None, independently of Body ownership. Only existing substantive method visibility changes. Actual mutable local bindings and bodies remain as required by those cores. There is no new forwarding public flush/reopen API.

Deterministic page values select the actual contextual layout, build_layout_input_in and sequence-field hooks. Source paths, page formatting and invalid-target checks remain. No new layout/sequence run or cache replay replaces an existing operation. TocFragmentIndex retains its actual self/XML borrow, with no account stored in the returned index/model. Recursive rebuild reborrows the same root, and finish/commit occur at the true accepting owner after otherwise successful old work.

Current bookmark projection used by inspection was traced as a distinct actual model projection rather than presumed to be the separate bookmark serialize/reparse helper by name. No additional output gap was established there. Pure namespace/marker/source token scanners retain their old lexical role and errors, while D1's concrete CT_P calls remain typed model reads.

The proposal preserves independent Word/Source policy, captured metadata/error order, physical counts/ranges, typed fallback and partial local output. Its directed tests require actual old-error priority, paid/failed prefix observations and same-input drop-parent sensitivity rather than generic Err or final-state checks. No new numeric API, allowance, Source authority, learned profile or baseline re-recording is selected.

## Totals and end

Defects: 1, Q-S961-INT-1830. Smells: 0. Nitpicks: 0. No additional public Rust API is required by the stated repair. Existing HLD5/API8/SemVer, full configured/strict/microscope/LOCAL/provider and final sprint riders remain due.

END. Return to Root for a distinct normal design remediation phase. No source or proposal correction performed.
