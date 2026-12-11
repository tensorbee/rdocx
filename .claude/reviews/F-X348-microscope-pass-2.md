# F-X348, microscope, pass 2

**Reviewed**: frozen working diff in `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x348-codex`, branch `work/f-x348-codex`, Base `635ecaa1ce376a19e2da54696d9eb37aa7e9533c`. Three tracked files, 1633 insertions and 18 deletions. The entire product, four added test bodies and HLD diff were read, together with the approved plan, prior microscope, worker handovers/progress, affected consumers and sealed runtime evidence.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

This is an independent implementation review. The reviewer authored none of the F348 product or fixtures. Only this report was written. No Source, tests, HLD, status, progress or evidence was changed. No runtime, import, test, Cargo, formatter, policy command, target access, process probe or cleanup was performed.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Source and contract assessment

The reviewed `crates/rdocx/src/field.rs` SHA-256 is `70c7c085575424db3bd9bb6bb18d47a7cfbd23a7acad3a9b07e66a63c1bd3b51`. HLD04 is `0f55ad64aa2c1dfd7ec804af359bd913d9534c0287098d2e6f8e94d0b01a3757`, HLD10 is `20a75420c03a2c49bd0b473e629edc199a021aa6d9f24a1b33f5916fbb6d5356`, and the canonical sole plan is `7c734518d0820578e4c371a0d2f0903b16ca1cf1d6246d12424a0f73100ed027`. HLD14 already contains the aligned contract and is unchanged in the worker diff.

The private projection at `crates/rdocx/src/field.rs:15657` has two actual semantic consumers, the reference collector at `:15408` and reference editor at `:16214`. It first executes the original Word-anchor getter, preserving its decoding and first Result. None returns immediately. The secondary scan examines resolved attribute keys, disables duplicate checks, avoids id-value decoding and stops on later syntax errors. Qualified relationship-id presence suppresses local collection/editing independently of value, prefix spelling or relationship graph. A foreign binding, unqualified id or foreign attribute does not gain relationship authority.

The original generic getter at `field.rs:15681` is unchanged. The patcher retains decoded map lookup and the existing raw value-span editor with its original escaping policy. It introduces no whole-element writer, relationship lookup, new refusal, public signature, dependency, feature flag, quota, Source credit or Field allowance. The existing scanners reach both Start and Empty events at `:15263`, `:15284`, `:15769` and `:15801`. Other field-instruction branches at `:16219` remain outside the repair. The direct full-byte tests and original-error comparison at `:25315`, `:25389` and `:25499` distinguish the collector and editor, aliases, foreign namespaces, empty/entity-spelled ids, local positives and old first-error behavior.

The consumer trace includes flat sections at `field.rs:5175`, rich sections at `:5280`, selected header/footer allocation and patching at `:7696` and `:7669`, copied comment identity patching after its own relationship map at `:6849`, and copied note remapping at `:7024`. `remap_fragment_companion` at `:8122` retains its existing source-aware and ordinary branches. Direct content cloning retains its namespace wrapper and common freshening route at `crates/rdocx/src/document.rs:17816` and `:40901`. The repair changes the common local-reference interpretation, without changing callers' admission, staging, relationship ownership, source/drop order or allocation policy.

The HLD04 and HLD10 edits describe qualified-id presence and physical OPC ownership consistently with that implementation. They do not claim native Word navigation, graph validation or a new binding surface. The large test fixture remains local to the existing test carrier and binary. Its helpers construct and inspect actual package owners rather than adding production indirection.

## Q115 closure and F382 boundary

Prior pass1 D1 is resolved for this frozen Source. The added public leg at `field.rs:26256` supplies `MailMergeValue::Fragment`, imports into a fresh host and proves an actual copied bookmark target `MailMerge1`, remapped note identity, physical full111 comment start/end/reference order and exactly one actual owned definition. The checks around `:26453` and the subsequent owner loop join the copied identities to the main part's real definitions relationships, then to each definitions part's own hyperlink relationships, target bytes, type and mode. They separately assert relationship-anchor preservation, local-reference renaming, exact hyperlink multiplicity/order, each child's payload, saved/reopened output and held donor/host purity. The earlier Text-only rich schedules remain separate shared-companion controls.

The local `xmlns:r` addition on the transported comment hyperlink at `field.rs:26264` deliberately qualifies this F348 fixture. It does not repair the separate root-only namespace lifetime defect registered as F382. Generated, normalized, saved and reopened byte observations come from actual package serialization. The inspected saved comment buffer retains a bound `r:id`, relationship anchor `Mark`, local anchor `MailMerge1` and both child payloads. No local-name-only parser or weakened id assertion substitutes for that binding. Root-only namespace preservation and arbitrary modern-comment transport are not accepted by this review.

## Evidence assessed and limits

Worker-relative evidence paths below refer to the reviewed F348 tree. No listed run was repeated by this reviewer.

- `base6-green4-run1/base6-public.log`, under `.claude/scratch/F-X348-implementation1/`, records actual old-product anchor failures after admitted premises. Its copied-owner observations at lines7528,7530,7531 and7533 show `MailMerge1` where the relationship anchor must remain `Mark`. Its aggregate at line9591 contains only the intended anchor failures, including the copied leg. This agrees with Root's adopted 31-anchor RED classification.
- `base6-green4-run1/green4-case-4.log:7528` and the three subsequent owner observations show `Mark` retained beside the independently renamed local target. The copied leg reaches all checks at line7578, and the function passes at line9591. The public roster is 21 distinct legs, comprising the original20 plus one copied-companion leg. The four saved/reopened owner observations are additional observations, not four additional legs. Nine template schedules, three rich/flat schedules, graph controls, refusal atomicity and admitted no-ops remain distinguishable.
- `mutants-run2/M1-selected.log:15`, `M2-selected.log:13`, `M3-selected.log:15`, `M4-selected.log:15`, `M6-selected.log:15` and `M7-selected.log:15` contain the intended semantic assertion failures rather than compiler/setup failures. The restored four functions pass in `mutants-final-case-1.log:16`, `mutants-final-case-2.log:14`, `mutants-final-case-3.log:13` and `mutants-final-case-4.log:9591`. M5 remains unsupported because the concrete helper has no graph input. It is not counted as executed or killed.
- Canonical `.claude/scratch/S96.1-restart-20261116-1/ROOT-F348-BASE6-GREEN4-RUNTIME1-AUTHENTICATION.json` records actual session95820 exit0, 12933 checks with0 mismatches, old RED, restored all-four GREEN and13 clean waits. `ROOT-F348-MUTANTS2-RUNTIME1-AUTHENTICATION.json` records actual session87153 exit0, 12980 checks with0 mismatches, six adopted semantic kills, restored all-four GREEN and27 clean waits. These are Root's authenticated runtime provenance, not new independent execution or target-current authentication by this reviewer. The sealed latest manifest authority is `0edf28c446d79588f3f3d6cc94952da57ef2d204d2d6041c36193dddf7e95c10`.

## Pending gates

This clean microscope is not local verification completion or whole-feature acceptance. Root reports that the current read-only scoped fmt batch found test-only formatting differences and will stop before Clippy. Formatting remediation, applicable scoped checks and their source applicability remain pending. This is disclosed gate debt, not an additional semantic finding or a claim that formatting passed. Any changed Source needs evidence applicability assessed before prepare/integration.

The original F331126 and F32970 asserting functions, complete integrated binaries, seven samples, installed Python legacy/grammar1 same-input comparison, Source/Field refusal/accounting riders, immutable49-entry hash harness, full verification, final schema/Word obligations where assigned, three-host SemVer/F321 and sprint-wide acceptance remain pending according to the approved contract. No baseline rerecord, native navigation claim, binding success, completed dependency, story completion or final sprint acceptance follows from this report.

## Not found

No additional defect, smell or nitpick was found in qualified-id semantics, original error precedence, namespace/event discrimination, raw value editing, local first-copy behavior, copied/shared owner joins, payload/order preservation, transaction purity, consumer composition, API/dependency scope or HLD alignment. Q115's missing copied-companion discriminator is closed by the actual new source and old/fixed evidence. F382 remains separately owned and unfixed.
