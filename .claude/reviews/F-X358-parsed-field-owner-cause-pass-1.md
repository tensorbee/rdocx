# F-X358, parsed Field owner cause, pass 1

**Reviewed**: Source15's failed mixed locked-partner fixture, its actual parsed Simple and Complex result producers, shared current-display selection and the private Ruby inventory. Reviewer `/root/f358_required_targets_contract` is independent of the Source13 to Source15 author. This is a source-cause audit, with no source remediation or runtime.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. The missing selected owner is caused by a shipping parser/display gap, not an unsupported fixture or permission to weaken the selector.

## Inputs and actual frontier

Read Source15 source and runtime HANDOVER files first. Authenticated all 17 Source15 material members under manifest94635d137404b6cc74e01a4196668008da7c035714130ef7f6df3c0f8014346a. Actual worker text.rs is 3007881 bytes, SHA-256 f2697c17bc12ebd7536ea7949ce522acea4659f3fa7c1dd894aafa326f6f5083. Worker progress is 46951 bytes, SHA-256 ae3c7a7e602354bf0cfe937ce34fc6d356871357856e254db846ed7771fcd69c. Canonical contract is 1556707 bytes, SHA-256 c6c1385a7f911869dcef48cead3ca1a8593c504eaed005170b3be60c3abdf8ed. Worker branch is work/f-x358-codex at11b52ba62cc2a321667e669f3afc8729e813ef3a. Both sprint records say in-progress.

Actual Source15 finite3 owned70397, personally waited by its author at1a4d7c, built and catalogued the exact unit successfully. The body fails at `crates/rdocx-oxml/src/text.rs:72749`, expecting an actual selected legacy Ruby below Field0. The first loop iteration is Simple. Prior required-work, three Field rows, original indices, both lock flags, zero-Ruby row and raw-source assertions passed. Later legacy/current mutation/refusal/custody assertions and the Complex loop remain unvisited. The review uses that recorded frontier and does not relabel it as a complete body or a Complex execution.

## Defects

### D1, ordinary parsed Field caches omit accepted Ruby base display and hide the retained typed owner

`crates/rdocx-oxml/src/text.rs:17864`
`crates/rdocx-oxml/src/text.rs:18829`
`crates/rdocx-oxml/src/text.rs:21777`
`crates/rdocx-oxml/src/text.rs:15509`

The exact fixture at `crates/rdocx-oxml/src/text.rs:72684` contains an ordinary qualified run-owned Ruby with rt reading and base legacy. The identical direct Ruby shape is accepted as a typed, source-equivalent legacy owner in the earlier direct control at `crates/rdocx-oxml/src/text.rs:72624`. No scalar assignment is performed on the parsed first Field before the failure.

For the Simple iteration, simple_result_ownership at `crates/rdocx-oxml/src/text.rs:18495` consumes the ordinary result run without selecting an ordered result. The nested-Field/note probe at line17781 is false for this literal, so parsing reaches the ordinary flat run path. That path already parses the run at line17858 and retains it in simple_cached_runs at line17921. The regular run parser accepts RubyRead::Typed at `crates/rdocx-oxml/src/text.rs:16009`. However, cached_result is filled independently by simple_result_run_display at line17864. The latter recognizes direct text and special items but treats the entire qualified Ruby as an unknown subtree at line18829, skipping it with read_to_end. Consequently the untouched parser-created cache is empty while the actual typed run's current base display is legacy. The annotation must remain excluded, but the base must contribute.

The plain Complex path has the same semantic omission through another publisher. complex_field_events already recognizes the actual accepted typed Ruby and emits a Result at `crates/rdocx-oxml/src/text.rs:20031`. project_complex_fields processes that Result at line21769 and uses field_result_content_text at line21777. That helper at line14226 delegates Ruby to CT_R::content_text, whose aggregate case at line15509 returns empty because structural callers must handle aggregates separately. The projection nevertheless retains the typed Ruby and its real captured source at lines21793 to21822, then stores the cached physical runs at line22171. Its parser-created scalar and display segment therefore omit the base too. This Complex cause is established by source tracing, not by executing the currently unvisited second loop iteration.

The current-owner selector is acting consistently with those incorrect producer values. At `crates/rdocx-oxml/src/text.rs:12445`, it finds the retained physical runs and recognizes direct Ruby. At line12454, their real base-only display must equal field.cached_result before those runs become current selected display. The actual leaf walk at line14040 descends only Ruby base runs, so legacy does not equal the parser's empty scalar. The non-nested fallback cannot recover a current Ruby from an empty scalar or segment display. The private inventory at line3016 consequently receives a non-run choice and does not fabricate the missing target. Changing the index, force-selecting the retained cache or bypassing this equality would revive genuinely scalar-displaced old content and violate the contract.

The existing parsed ordered-parent control at `crates/rdocx-oxml/src/text.rs:46996` does not cover this flat case. Its bookmark markers force an ordered current result, and the source construction derives cache text through field_result_paragraph_text at line17723 or the corresponding ordered Complex path. That helper at line14235 uses the accepted structural paragraph walk. Its successful SEED and typed Ruby assertions at line47024 therefore coexist with the ordinary-path defect. They are not evidence that the failed literal is unsupported or raw-only.

This violates the supported Simple and Complex outer-Field base visibility contract at `.claude/plans/F-X358-design.md:533` and the explicit selected-owner policy at line420. Imported legacy missing properties remain an admitted source-equivalent no-op. Their absence must not erase a correctly typed base from the parser-created display before Native automatic completion.

## Recommended remediation

Repair the two actual scalar/display producers using the existing structural base-only Field display semantics for actual accepted typed Ruby. Preserve the real parsed run, physical owner, original source facts and cached source bytes. Share the substantive accepted-Ruby base-fragment logic between the Simple and Complex construction paths. Reuse the existing base-only leaf traversal where suitable. Do not parse or materialize a second Ruby, add a second selector, force a cached alternative, change the scalar-equality guard, or infer Source from output equality.

Simple's old raw display scanner deliberately retains some spelling distinctions, including paired tab/br and unsupported or foreign children. A blanket replacement with CT_R::text or cached_run_display for the whole raw run would change those independent contracts. Preserve those old non-Ruby paths and their error, namespace and read-budget order. Add Ruby display only when its actual run parser accepted that physical owner. Unsupported or foreign raw Ruby must stay opaque. Complex must likewise keep its special deleted-text and page/column break spelling, physical source correspondence and existing per-result work. An aggregate base requires real fragment accumulation, not an invented borrowed string or annotation text.

The direct consumers of field_result_content_text are closed by source inspection. cached_field_result_leaf_text at `crates/rdocx-oxml/src/text.rs:14175` is reached after next_field_result_leaf has already descended Ruby bases at line14040. Accepted paragraph text at line24721 has its own Ruby-base branch before the scalar helper. Those paths already handle aggregates structurally. simple_result_run_display has only the one production call at line17864. The identified changed publisher closure is therefore the Simple raw-display construction and the Complex Result display accumulation, with their shared base-fragment provider and actual callers reviewed after repair.

Keep the exact failed mixed fixture and its strong actual-target, current mutation, explicit lock and held-state assertions. Add or retain genuine both-form ordinary parsed positives that prove typed Ruby retention, cached_result and base display equal legacy before selection, original source-equivalent no-op, three unshifted Field rows and no automatic work for the locked legacy partner. Require the full later existing mutation/refusal/custody tails to execute on the repaired source. A separate true scalar-override negative must still suppress the old Ruby. Also cover mixed neighboring text, rt exclusion, empty base, source prefix aliases and raw/foreign or unsupported owners, plus the old special-break behavior. Preserve the actual failed Simple epoch. Complex remains unqualified until its real body runs. Do not enlarge allowances or count generated display bytes as new input.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Not found and limits

No evidence found for an opaque-only Ruby fixture, a deliberate user scalar override before the failure, an ordinal mismatch, a needed lock exception or a defect in required-only vector filtering. The direct legacy control and ordered parsed-parent controls exercise different already functioning paths. No product or fixture was changed, no runtime was launched, and no gate or source authority was granted. Only this review file was written. Review END.
