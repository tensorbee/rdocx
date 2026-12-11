# F-X360, code microscope, pass 1

**Reviewer**: Codex `/root/contract_360_fresh`, actual independent nonauthor invoked by the INT under `/run-sprint`.
**Reviewed**: Formal worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x360-codex`, branch `work/f-x360-codex`, Base `4af5f1fc51751ab24ed2ed3f7cbe7f8330a14ae5` through frozen implementation `727d9c2e30fddbbdf190621c9daf1c98099ee432`. Five changed files,1134 added lines and32 removed lines. FORMAL-REVIEW.diff has1232 lines.
**Verdict**: 0 defects, 0 smells, 0 nitpicks in the bounded F360 implementation. The implementation microscope exit condition is met. EXT40 and the named final provider-composed gates remain failed or pending as detailed below. This is not whole-feature final acceptance or completion.

The worker is clean because its tests and implementation were committed before this review. Under the INT's explicit `--working` assignment, the audited scope is the frozen formal Base-to-implementation diff, including tests-only36121195 and implementation727d9c2e. An empty current working-tree diff was not used to substitute for that scope. Paths and line numbers below refer to this frozen worker unless explicitly marked canonical or private evidence.

## Defects

Zero new defects found.

## Smells

Zero smells found.

## Nitpicks

Zero nitpicks found.

## Independence and authentication

I authored neither the original plan/prototype nor the formal implementation. I previously performed the nonauthor design-contract audit, which does not substitute for this implementation review. The final formal HANDOVER and REVIEW-SOURCE manifest were read first, then the actual diff, approved contract, progress, Source lease history, controls and mutation receipts. Repository guidance, canonical microscope/verify/risk rules and generated adapters retain their authenticated identities from the prior review reads. F360 remains in-progress with an approved contract and actual F331 LOCALdone ancestry.

The formal handover hashes to `f4cb91bed3e55b1b62b1e7e71473594401c64dbbb8e6125d00a355e3843cb605`. REVIEW-SOURCE/MANIFEST.json hashes to `36c56137c36035b949d4517a351abfac103b32bba1606348f1c97e7d81cc08bf`. All five manifest paths match the worker. All358 entries in FIXED-INPUTS.json and REVIEW-SOURCE/INPUTS358.json independently match the physical worker. The exact compile-manifest hash is `1fda6fb123052eb4891f34e78356d948e4aa52ed52ebb5004cc953121343665f`.

I reproduced the formal Git diff from the actual Base and implementation commits. It exactly equals FORMAL-REVIEW.diff, SHA-256 `77a4a53319d408bdad9d1f63e32952b0b2a539acf20b28ec7b09912c6316db45`. Tests-only36121195 adds374 lines in the existing field test module and612 in the existing integration entrypoint, with no removed original bytes or production correction. The later production change is the finite helper and HYPERLINK dispatch. The complete Field and integration files match the independently reviewed prototype byte for byte, but actual formal builds and executions have their own source and artifact identities.

Base/fixed build receipts, retained executables and semantic logs authenticate. Every one of15 mutation variants and the restored stage has an authenticated executable, log and358-input manifest. Each mutation changes only field.rs relative to fixed compile inputs, its retained full field source matches that manifest, and all recorded variant builds succeed. RESTORE-358.json exactly equals FIXED-INPUTS.json. The restored artifacts were actually rebuilt and executed after that restoration.

Both sets of16 existing control logs authenticate against their actual formal artifacts. Every selected control reports exactly one passing test, rather than zero selected tests or a whole-binary pass. The six scoped gate receipts retain their actual commands, worker cwd and unchanged358 inputs. Initial metadata setup/guard failures, the stopped quadratic comparison helper and tool-label corrections remain disclosed without semantic credit.

## Logic, callers and preservation

`crates/rdocx/src/field.rs:15542` is the single concrete private HYPERLINK selector. Whole switch names compare ASCII-insensitively. Exactly one leading backslash with a nonempty remainder denotes an option. Quoted words, a lone backslash and UNC words remain word candidates. Known required l/o/t/star/hash/at operands are consumed before filename classification, m/n consume none, inherited r/s/d/b/f retain optional operands, and unknown options consume only an explicitly quoted next word.

Any unconsumed positional word suppresses local mapping, regardless of whether it appears before or after a selected local location. A UNC consumed as an actual option operand does not itself suppress the location. The first complete l operand is retained. A missing required operand cancels the entire selector result, including a previously selected location, without introducing a public parse error. Missing inherited optional operands and unknown options keep their approved distinct behavior. This implements the adopted finite repository policy rather than inferring undocumented Word execution behavior.

`crates/rdocx/src/field.rs:15592` dispatches only HYPERLINK to that helper. Other reference kinds retain the original parsed-arity loop. The lexer at `:15476`, physical UTF-8 spans, quoted escape handling and common selected-word return remain unchanged. The slice after the leading backslash is justified by the preceding ASCII switch test, and selected indices originate from a checked next-word lookup. No new untrusted-input panic was found.

Collection at `crates/rdocx/src/field.rs:15445` and remapping at `:16268` share the same selector. Simple and complex field callers still enter through the existing qualified identity readers and edit planner. I traced body identity inventory, copied-body editing and companion/reference callers, including existing fragment import and template copy paths. The change introduces no alternate publisher, evaluator, Source carrier or credit policy. The remapper still replaces only the selected instruction span when the exact decoded name has a different mapped value. It does not access an external UNC path.

The original32 public assertion at `crates/rdocx/tests/integration_test.rs:52446` compares namespace-qualified saved instructions against independent expected strings and exact bookmark identities through the three actual template APIs and rich sections. The new role tests at `crates/rdocx/src/field.rs:25332` and `:25557` check selected span/value, collector and remapper agreement, preserved14/17 witnesses, unknown and required/optional roles, quoted escapes, Unicode offsets and first repeated l selection. They accumulate actual per-row failures before asserting.

The EXT40 assertion at `crates/rdocx/tests/integration_test.rs:52603` uses actual rich per-record repeat-region, rich/flat sections and flat per-record routes. Passive header/footer fields and independent per-record documents remain no-copy controls. They are not evidence that newly copied related scalar/field owners succeed. Selected formatter cases compare full original ContentLocation with nonzero owner context. The assertion retains correct desired output for the entity case and is not weakened to accept the wrong Loop target.

Existing Source/factory and atomicity controls retain real ownership and failure discriminators. For example, `crates/rdocx/src/document.rs:108621` rejects foreign production, `:108665` keeps generated roles and sticky failure, and `:89249` checks late callback failure after earlier mutation against complete prior bytes. The original F331126/28 and F32970/44 expectations were not replaced. New tests are appended to existing owners, with no new binary, public API, dependency, trait, generic, module or feature flag.

HLD04 and HLD10 now state the same option roles, unconsumed UNC filename rule, missing-required boundary and shared collection/remapping policy. These are the approved bounded impact files. No current Source authority, lower parser, callback identity or final physical-event repair is claimed by those edits.

## Independently observed formal executions

Selected test bodies and helpers were inspected before immutable replay. They use in-memory packages and asserting observations. Output was captured in memory with pinned Rust1.97.1 PATH, stack8388608, one test thread and PYTHONDONTWRITEBYTECODE=1. No Cargo, target, probe, source or evidence write was performed.

| Actual formal artifact and selection | Reviewer outcome |
| --- | --- |
| `runs/base/rdocx fx360_` | Exit101, both role assertions fail. All91 grammar rows and preserved14/17 rows are attempted. |
| `mutants/restored/rdocx fx360_` | Exit0, both role assertions pass. |
| Base original32 public assertion | Exit101, exactly16 UNC failure labels and16 passing controls, all32 calls reached. |
| Restored original32 public assertion | Exit0, all32 calls reached and pass. |
| Fixed EXT40 assertion | Exit101, all40 selected cases attempted, the same eight Source refusals and one rich-region entity-slot wrong output remain. |
| All15 formal shipping mutation variants, role group | Every actual replay exits101 with semantic test failure after its successful producer build. |
| K1 and K10 public32 assertions | Both actual replays exit101 after successful builds, as separately required. |

These are formal worker executables under `/private/tmp/rdocx-s961-f360-codex-evidence`, not prototype or current-target substitutes. The32 paired existing control executions,16 on each source, remain authenticated recorded observations. Their assertions and selected membership were inspected, without replaying unaffected broader suites merely to relabel valid evidence.

The mutation campaign distinguishes UNC-as-switch, global UNC suppression, known arity/flags/formatting, missing required operands, unknown bare/quoted handling, inherited bare and optional-missing roles, premature selection, last repeated l, all-occurrence replacement, character/byte offset confusion and collector/remapper divergence. K9A and K9B are two variants of one ID, giving14 IDs and15 actual variants. No compilation failure is credited as a semantic kill. Restoration and rebuilt positive execution remain separate from the negative runs.

## Known failed boundary and final debt

EXT40 is failed as a whole. Its31 desired-boundary rows are not a whole-matrix GREEN. The exact eight refusals are external/simple/cell/3/formatter, external-after/split/body/3/v1, external-after/cdata/body/3/legacy, external-after/entity/body/3/formatter, tooltip-unc/split/body/3/formatter, tooltip-unc/entity/body/3/legacy, tooltip-bare/cdata/body/3/formatter and legacy-optional/entity/body/3/v1. The remaining wrong output is tooltip-unc/entity/body/3/rich-region, where instructions retain Loop while copies own MailMerge1 through MailMerge3.

The unchanged identity reconstruction at `crates/rdocx/src/field.rs:15217` and `:15699` handles instruction Text/CData without a GeneralRef arm. That existing F353D2 event/slot obligation is not repaired by the finite selector. F353/F336/F333 retain the named provider-composed Source/range/related closure debt, and F365 retains callback identity. The shared Source error message does not prove a common internal cause for all eight refusals. Earlier prototype backtraces remain attributed to their actual two diagnostic inputs, not new formal all-refusal attribution.

The approved LOCAL gate intentionally separates this successful bounded grammar repair from those final composed obligations. No failure was turned into an ignore, accepted wrong value, increased allowance or claimed Source success. Existing incomplete provider gates remain due after the required dependency ordering and actual policy adoption.

All six scoped gates have actual0 receipts: workspace formatting, rdocx all-target/all-feature check, strict all-target/all-feature Clippy, prose,26 generated adapters and whitespace. These do not supply full workspace, Source/resource/schema, installed binding/Python, CLI/WASM, native Word16.115, hash49, hosted CI, three-host SemVer, RSS/timing, risk or final sprint verification/review/delivery. Those obligations remain pending.

The49-entry baseline remains byte-identical at `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`. F360 expects no harness delta. No generator, fresh hash check or baseline write occurred during this review. Any additional source or integration change requires its normal applicability and affected verification checks.

## Not found and handback

Correctness: zero new findings in finite selection or other-field dispatch. Contract: zero new findings in the bounded scope, consumer paths, preserved decisions and gate partition. Panics: zero new findings in the added code. OOXML/source: zero new child-order, namespace, unrelated-byte or allowance change found in this selector diff. Tests/provenance: zero new findings after actual Base/fixed/mutant authentication and replay. Structure/API: zero new findings. HLD/prose: zero new findings in the bounded impact edits.

Immediately before this report, all358 worker inputs still matched the frozen manifest, worker HEAD remained727d9c2e, its tracked working tree was clean and baseline49 was unchanged. Only this canonical review file was written. The held worktrees were not accessed. Review pass ended, all review ownership returns to the INT. No remediation, preparation, commit, status change or selfapproval follows this pass.
