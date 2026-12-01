# F405 Source13 Native-core incremental pass1

**2 defects, 0 smells, 0 nitpicks.** Q1756 is the actual test-caller compilation failure. Q1757 is an introduced debug reopen comparison that treats sequential resource accounting as equivalent input state. This is an intermediate source review, not provider or LOCAL completion.

## Scope, independence and binding

Authenticated all36 members of `.claude/scratch/F-X405-implementation-checkpoint13-20261201/MANIFEST.json`, SHA-256 `eec852ad7eaf5c37cd080d792b618eddf8b6156a9fad3fbc07fd36ee4ed41620`. Read HANDOVER first, the complete56561B owned diff and all affected contexts/callers in comments.rs, document.rs, field.rs and template.rs. Independent in-memory application reproduces all four after-images exactly. Reviewed inverse/preservation, ownership, caller, test and provenance material.

All355 current source entries and modes, configuration30 and HLD5 match the frozen packet. Source map is `e9694ec1bea2d5b24b8bb9ff243a9458f4a0688ef636afc88c7b257e7b121b37`. Progress matches `53d3936652d8a8218af9677cdc2adf9c1422156a1a902b81adf0f1c76e053598`. Root plan remains89645b8dbd9bcd6ae9156b622e23c5221abcf2a26e3300f8cc42daa56e02abf1, distinct from historical worker9e356 and Basef6f3153b. Other351 files, comparison and all lower source remain Source12 exact.

I authored no Source13 product code or test assertions. My earlier upper thirty-row material remains excluded from new independent assessment and is byte-preserved. The ended Q1749 normal prose phase and its independent review/adoption are separate from this F405 audit.

Citations below use Source13 worker-relative paths. Matching immutable upper images are in the packet's after directory. Lower references were checked against the authenticated unchanged source set.

## Defects

### D1. Q1756: three existing test callers still invoke the removed reopen method

The core was renamed to reopen_staged_in with an added optional capture operand at `crates/rdocx/src/document.rs:34040`, but existing tests still invoke reopen_staged at lines98273,98292 and98908. These are three sites of one incomplete caller migration.

The actual Root-owned CHECK renders three E0599 errors for these exact calls. Fix the callers with their genuine independent/parent disposition, retaining their original input, in-memory/ZIP selector, expected outcomes and assertions. Neither deleting those tests nor adding a facade that silently drops an inherited parent would close the contract.

Evidence: `.claude/scratch/F-X405-Source13-CHECK-native-preparation2-20261201/EXECUTION1/CHECK.stderr`, SHA-256 `01cafd78e450cfbc51bfab04a80995cf5895cb7c1c8bf6a709e79af09d3586e8`. The child receipt records exit101,17.068280542s and qualified before/after source guards. Root reports owned98777 actually waited for outer1 and released the lane. A sealed execution manifest had not been supplied at this review's close, so this report does not claim full sealed capsule authentication. The empty CargoJSON error_records list is not evidence of zero errors: stderr contains the three rendered diagnostics. No production type error was shown, no warning-free claim is made and no semantic body ran.

### D2. Q1757: the debug ZIP reference inherits the real reopen's already spent account

`crates/rdocx/src/document.rs:33987` calls the actual reopen with capture. The debug reference then calls the ZIP route with that SAME mutable account at line33991, before assert_same_reopen compares their Results. The wrappers suppress only the old diagnostic work counters, not ParseCaptureWork's namespace debit or sticky state.

The two executions therefore do not start with equivalent numeric state. The actual operation may spend namespace allowance or retain a caught refusal before the reference begins. In-memory reuse and full ZIP parsing also reach different reader work, as the retained versus full-parse branches at document.rs32740 and34072 show. The reference's contextual readers can subsequently refuse using the shared parent at lines32743,32945 and32973. That is a legitimate resource-state outcome of the sequential operations, not proof that the two old parser semantics disagree.

If the actual reopen is Ok and the reference alone reaches a Body refusal, `assert_same_reopen` enters its panic arm at `document.rs:10605`. If both return errors for different reached stages, its error-string equality assertion at line10603 can likewise panic. The parent's success finalizer after prepare/reopen cannot translate an earlier panic into the required ordinary Body error. ParseCaptureWork::admit_namespace and finish retain sticky refusal at `crates/rdocx-oxml/src/document.rs:6590` and6607, independently of the debug work suppression.

This is an introduced source-proven resource-state equivalence mistake. No current runtime witness or exact exhausting fixture is claimed. It is separate from known unfinished flush/fallback instrumentation: the newly shared mutable operand itself invalidates the old unconditional equivalence assertion under resource-sensitive outcomes.

Normal remediation must distinguish the old semantic comparison from the new shared-account refusal, while preserving actual reached charges and the primary old escaping Err's priority. Do not skip the existing reference, reset/clone/renew allowance, acquire from generated ZIP output or blindly pass None. If the exact treatment of a reference-only Body refusal needs an explicit contract ruling, make that bounded ruling and obtain independent affected review. A directed contextual test must reach different resource frontiers through actual producers and verify an ordinary refusal without masking a genuine old parser disagreement or panic.

## Other affected closure assessed

No additional defect or smell was established in this bounded increment:

- The validator keeps main/note/comment/glossary typed checks before actual Native acquisition at `document.rs:30202`, then preflights Fields with the retained parent at line30237. Independent success returns ownership for continuation, while the compatibility facade finishes it. An inherited caller does not acquire or finish a child owner there. Escaping old errors still return directly.
- Native acquisition selects actual current held roots and OPC Arc slots through field_story_source_slots and field_body_work at `field.rs:1015` and1062. The header/footer/related-story selections retain the old order and internal/duplicate filtering, with fallible metadata growth and no XML parse to manufacture storage. Template uses its actual XML input slots, excluding binary members. No relationship name alone contributes bytes.
- Field preflight and current normalization receive the actual optional parent at `field.rs:22926` and22946. Recursive normalization forwards it. The old raw-equality catch remains visible as declared unfinished work, not an invented completed path. Actual active production callers in the migrated staging/template core supply Some. Legacy/test None and still-unmigrated continuing callers earn no full closure claim.
- The contextual staging/reopen paths propagate the same parent through current-model preparation and both package-open routes. Main, notes and comments select contextual readers where actually parsed. The old note unwrap_or_default catch is preserved, so sticky refusal must remain visible to the ultimate success boundary. No generated-output reseed is added. Q1757 limits the debug comparison's treatment of that shared state.
- Template moves the owned MODEL state into the actual Scoped constructor at `template.rs:2838`, using the lower TemplateBodyInput overload that consumes its existing Mutex. The exported handle is numeric custody, not Source permission. No-change acceptance and both publication/commit routes check that same state at lines3356,3364 and6642. No second numeric root is inferred from map/cursor/source absence.
- The selected fragment comment reader obtains its parent from the real evaluation operation at `field.rs:10815`. Empty imports retain their immediate path, while ordinary evaluation=None remains independent. Common comment parsing receives the added sixth operand without changing require_proven_unselected, selected/None semantics or override order. Template preparation still precedes comment proof and final acceptance at `document.rs:33930`.
- The1029 existing test names/order and literal/numeric sequences are preserved statically. No new body was added. That preservation does not prove callability, as Q1756 demonstrates, and is not runtime qualification. Unchanged Source12's three paid/exhaustion/sticky lower controls retain historical source applicability only.

## Limits and disposition

The four-file increment explicitly leaves lower Field writer/detached/source-replacement and raw-equality fallback, evaluator/layout/REF/TOC roots, flush/property/comment-proof writer continuations, remaining validator lifetimes, complete real-work accounting and directed Native controls unfinished. Q1694 is not complete. Layout/Table/HTML/Markdown, HLD, original LOCAL/four-configuration, full working/scoped and final gates remain due. Those declared later duties were not manufactured into incremental defects.

Source13 is compiler-failed and has no semantic RED/GREEN qualification. Defects: **2**. Smells: **0**. Nitpicks: **0**.

Only this review was written. The pass ends and returns control to Root.
