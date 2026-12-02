# F-X358, Source10 Layout applied review, pass 10

**Reviewed**: The complete six-file owned diff and separate preformat/format epochs for Layout engine, resolver, table, notes, test-only paginator and the eleventh lower Ruby coordination method. Operative contract is canonical1551386B SHA17cc8885b4dd7c2dd182ccc20495006d73cde3eb7c0cb32f2143d86d84772c05, including adopted Q1981. This is independent of the source author and scoped compiler actor.

**Verdict**: 3 defects, 0 smells, 0 nitpicks. No source fixes.

## Defects

### D1, furniture calls borrow the whole Engine and its completion field concurrently

`crates/rdocx-layout/src/engine.rs:5560`

The call passes mutable self at5561 and mutable self.ruby_completion at5569 to layout_header_footer. The final-section call repeats the same conflicting pair at5666 through5675. The helper really takes mutable Engine and a separate mutable completion context at16674. These are overlapping mutable borrows, not two disjoint field borrows. Both calls fail E0499, preventing Layout compilation regardless of whether a runtime input contains Ruby or furniture.

Reconcile the private Engine/furniture transport so that one actual operation context is forwarded without borrowing its whole owner and the field simultaneously. Keep that same lazy manager through actual body, furniture, table, note, drawing and autofit consumers, preserve error/drop behavior and reusable-operation reset, and retain public standalone signatures. A new manager per furniture call, context clone, TLS or changed public API would not satisfy the adopted contract.

### D2, fallible table collector leaves its concrete error type ambiguous

`crates/rdocx-layout/src/table.rs:2034`

The new retained-context closure ends with untyped Ok(()). Its earlier allocation/size errors use OxmlError, but the surrounding question-mark conversions and multiple From implementations do not determine the generic visitor error type. Actual compilation reports E0282 and E0283 at2034. The old infallible collector explicitly fixes Infallible, while this second concrete instantiation has no corresponding error annotation.

Concretize the retained collector's existing Oxml result type. Preserve both real collector instantiations, the checked length/isize/reservation errors and old renderer's infallible continuation skip. No new public error type, trait or algorithm is needed.

### D3, spacing-only helper receives an unused completion parameter

`crates/rdocx-layout/src/engine.rs:17194`

price_furniture_paragraphs now takes completion and its actual caller forwards it at17143. The complete body at17196 through17208 only prices already laid-out spacing and borders, never measures Ruby or forwards a context. The new operand is unused. The ordinary compiler emits unused_variables at17194, which fails the required warnings-as-errors gate later. It also extends a private signature across a seat with no completion consumer.

Remove this unnecessary operand and its matching call argument while preserving actual context transport to the earlier furniture paragraph/table measurement seats. Renaming it to suppress the warning would retain the needless transport.

## Smells

0.

## Nitpicks

0.

## Source and compiler authentication

Read HANDOVER first and authenticated all81 members against manifest `dd2561efbd904f639364ab36bc19348ef7228aaa399b9e94f9aa1381be34c1ce`. Read COHORT-ACCOUNT and every owned diff, including all five new test families and the old-test operand migrations. Current full7807 tracked and355 source maps, index/filesystem modes, config29 and HLD5 are exact. Root canonical17cc8885 is exact. Other7801 tracked and349 source inputs remain unchanged.

Independently reconstructed each of the six complete owned diffs forward and inverse. For every file, the semantic before-to-preformat, preformat-to-final and format inverse reproduce the archived whole images exactly. The lower predicate body is unchanged, only documentation and public visibility differ. Resolver body is unchanged. Paginator changes remain inside existing tests. Scoped rustfmt's successful parse/format receipt is not compiler qualification.

Retire separately executed the ordinary four-crate CHECK against this frozen epoch. Actual owner75871 was personally waited96429b, exit101, all one child END and four guards qualified. I read the complete raw stderr and authenticated all20 receipt members against manifest `5dcfc27679be392b1af3eab0e476d16ef7c0109e2ccd23932bbb5af02e935106`. Evidence is `.claude/scratch/F-X358-source10-check1-20261202/EXECUTION1/CHECK.stderr` and AUTHOR-OWNER-WAIT.json. I did not execute or wait that compiler. Four primary E0499 reports represent D1's two calls, E0282/E0283 represent D2, and the unused completion warning represents D3. Library-test reporting repeats the same roots. No runtime body ran and no semantic RED/GREEN follows.

## Affected mechanism assessment

The narrow seven-argument complete_ruby_properties at `crates/rdocx-layout/src/engine.rs:18862` is exposed through the existing public engine module. The resolver is public at `crates/rdocx-layout/src/style_resolver.rs:587`, the additive table companion is public at `crates/rdocx-layout/src/table.rs:2003`, and the existing per-Ruby predicate is promoted at `crates/rdocx-oxml/src/ruby.rs:741`. The eleven-callable inventory and remaining HLD10/client/SemVer/F321 work remain genuine public-surface debt despite doc-hidden. Predicate false is not used as Source, raw validation, ready-coordinate or publication proof. Native explicit None reset remains a separately forced future coordinator path, not canceled by that boolean.

Actual measurement and painting share measure_ruby_inline. Missing-property candidates use the actual outer-before-child resolver, first visible scalar context and first-run/containing fallback. Base size precedes annotation size quantization, then the same narrow measured ascent/descent supplies checked generated raise. The selected one-size hpsBaseText behavior intentionally freezes heterogeneous base sizes, as the contract explicitly requires. Existing explicit signed raise continues into the signed geometry composition. Language uses the actual script slot and inherited language, with explicit empty yielding und, XML-safe and84-character generated checks. Raw/dirty and supported explicit fields are copied rather than parsed away. Complete explicit values return without completion font work, and qualified unchanged legacy layout uses the unchanged lower eligibility policy.

RubyCompletionContext owns a lazy deterministic embedded-plus-bundled manager at `crates/rdocx-layout/src/engine.rs:18413`. Actual operation entrypoints reset it at4858 and5019. Completion atoms and their FontIds do not enter the prepared property vector. The later painting pass remeasures with the actual painting manager, retaining font contributions only for painting. Nested ordinals/subtree ends account for empty-base painting skips. No whole LayoutInput clone, new font tier authority or source allowance is introduced. D1 blocks the intended furniture transport in compilable source, but does not justify replacing that operation ownership law.

Reviewed actual paragraph, table, nested table/control, notes, drawing/textbox, header/footer, autofit and Engine reuse seats. Public standalone paragraph/table calls keep their signatures and own temporary contexts for the complete call, while private nested measurement seats inherit. NoteRegistry's production paragraph and table routes forward the context. Test-only paginator calls do not change production routing. D3 is the one introduced context operand with no actual measurement consumer.

The table companion and old renderer use one substantive accepted table/row/logical-grid/conditional traversal. The old collector still skips whole vertical-merge continuation subtrees and avoids cloning run layers just to discard them. The new collector includes retained-current continuation paragraphs, returns genuine held paragraph references and cell conditional run layers, checks its output growth, and delegates nested tables to their own context. Inline controls, admitted revisions and drawing paragraphs inherit the containing cell until an actual nested table intervenes. Two real error/collector instantiations justify the private generic. D2 is a concrete typing defect in that selected implementation, not a reason to duplicate the traversal.

## Acceptance evidence limits

Read the five actual new families: style/outer/child11pt,24pt and13.5pt quantization, explicit/raw and empty/hidden metrics controls, script language and generated numeric refusal, mixed legacy/fresh/nested ownership with one manager, and table continuation/omitted-grid/explicit-conditional/nested-style contexts. The expected counts and values are independent inputs, not runtime-tuned observations. Complete-explicit no-font uses a real empty font manager, and legacy/fresh classification uses a genuinely parsed original model versus a fresh owner. All are UNCOMPILED and UNRUN. Old signed geometry assertions and old test operands retain their own qualification debt. Source construction and test assertions do not prove actual positioned output or Word parity.

Native current-owner carriers, publication/lifecycle/reset dispatch, occurrence-qualified REF/evaluator/SEQ, complete G1/G2, A1-A18/M1-M14, provider ancestry, API/HLD and final LOCAL/rider gates remain acknowledged future work. They are not counted as additional defects in this applied cohort. No additional correctness, preservation, namespace or structural defect was established by this pass beyond D1-D3.

Only this report was written. No source, plan, progress, formatter, compiler, runtime, target, executable, process probe or controller action by this reviewer. Review phase END.
