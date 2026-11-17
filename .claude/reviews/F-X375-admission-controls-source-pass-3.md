# F-X375 Code4 controls4 source review pass 3

Verdict: 2 defects, 0 smells and 0 nitpicks. New Q245 and Q246 require remediation. Continued Q231 is closed at source level only. All control execution and P1 remain pending.

## Reviewed state and independence

Packet: `/private/tmp/s961-f375-code4-admission-controls-proposal4`. HANDOVER SHA-256: `bd02c252f7fef731e8898303b9b6a9c6a29d4b3d27f75e4f34c405f092a3c92a`. Manifest SHA-256: `7a4753701539f4c9f72d04f34d6836ab14986c97d9c9c666e3ee811273fb4c77`. Independent file checks authenticated all6840 payloads and382239698 bytes, complete regular membership, single links, hashes, lengths, full modes and mtimes. All1946 controls3 and2924 Source8 named physical beforeimages matched. The original129 recipe entries remain exact.

The actual matrix contains167 unique historical/authored keys and166 applicable keys, with one explicitly ineligible historical inferential positive. Seven old carrier-fault keys and16 new late-meta keys remain mandatory. The copied actual Root41 ISSUED-INPUTS bytes are exact. No169 count is asserted.

This reviewer authored documentary resource ledgers and Source8 review5bc33fdb, not this executable driver or adapter. Those ledgers receive no independent approval from this pass. Earlier controls3 review2d7403a9 and Source8/factory baseline evidence retain their original inherited-author limits. This pass independently assesses controls4's complete changed driver/adapter/input/error/IO composition. No candidate import, AST, function, control/P1, helper, OS/process, Cargo or Source/Target operation ran.

## D1, new Q245: original unit operands can bypass provenance

`context_adapter.py:265` requires only a nonempty unit_fact_sources dictionary. The loop at lines266-272 authenticates whichever argument keys that dictionary supplies. It never requires the complete literal source-key set for the selected consumer.

A session-facts unit can therefore bind only lease while child, actual_wait and original remain caller-created unbound values. A final-facts unit can bind only observation while view remains unbound. The actual helper call at `controls.py:113` or line118 can then reach or accept its semantic predicate without mechanically establishing all original operand correspondence promised by INPUT-CONTEXT-CONTRACT4. Genuine Root admission of a seed does not make the implemented subset check equivalent to the required complete source check.

Recommendation: require exact frozen per-consumer unit_fact_sources key sets before any mutation or invocation. Session facts require lease, child, actual_wait and original. Final facts require observation and view, plus the existing actual raw references. Callable scopes require their actual operand keys. Keep separately fixed C32 context/argv expectations constant. Missing, extra, mismatched or wrong-type original bindings must block before edits and candidate execution. Add genuine complete-source positives and omitted/extra/mismatched binding controls. Do not fill unavailable originals or fabricate full proofs.

## D2, new Q246: pre-alias setup IO is outside actual descriptor custody

`controls.py:268` calls prepare_case without its caller-owned CaseErrors. `context_adapter.py:256` reads original unit facts without an audit. Direct-unit setup at lines300-305 writes actual before/raw/input documents without an audit. General preparation reads originals at lines493 and561, writes materialized inputs at line597, rereads the containing record at line634 and writes CONTROLLED-INPUTS at line636 with the same omission. FileAliases constructor validation at line327 also precedes its tracked interval.

These operations run before the candidate FileAliases interval and do not enter errors.io_active. On a genuine primitive close failure, read_bound/write_new preserves the thrown error but retains no registered descriptor in either actual owner map. CaseErrors.protect's final qualify_io at `controls.py:198` checks only registered IO. FD-QUALIFICATION can consequently show an empty carrier roster despite a still-open setup descriptor. The case remains fatal, but that is not the required actual same-resource disposition or evidence of an empty real roster.

Recommendation: pass the existing concrete case audit through prepare_case, prepare_direct_unit, unit_input, constructor/pre-alias reads and all setup writes/rereads. Retain registration and real close-return history on every failure path. Keep genuine registration-failure/numeric-reuse semantics and qualify the same actual descriptor without clearing a map or crediting process exit. Add real early read/write/close failures. Admission before the per-case lifetime also needs an explicit separately owned IO scope rather than an implicit empty case roster. This carrier consumer is distinct from F387 Q241 and is registered as Q246.

The already tracked candidate interval remains valid source evidence within its declared scope. This finding does not relabel its actual reads/closes as untracked or invalidate original runtime receipts.

## Q231 source closure and meaningful tests

`controls.py:174` defines one CaseErrors owner with the original object/trace acquired before fallible event bookkeeping. Its protect boundary at line191 includes actual local IO qualification on success and failure. The actual per-case caller at `controls.py:467` creates that owner before setup and retains it through attempted_case, fault/meta consumers and publication. The genuine P1 caller at line435 uses its own same-path owner. Aggregate summary has a fresh owner after each completed intentional-error scope.

`actual_fault_control` at `controls.py:329` protects its whole setup, frontier, identity, real read, re-raise, document and persistence stage. `meta_failure_control` at line377 passes the SAME owner and inspects the immediate inner thrown object before outer protection can mask a wrong primary. Removing the inner guard would expose later F and fail that discriminator. Six-stage E+R/Q controls, real partial read and one-byte persistence, and separately labelled positive/P1-mechanism companions provide meaningful unexecuted sensitivities. They do not claim actual genuine P1. These changes close continued Q231's first-cause escape at source level. Q246's missing descriptor enrollment is a separate remaining issue.

## Full input and IO caller inventory

| Consumer | Actual boundary and disposition |
| --- | --- |
| main admission, controls.py408-433 | Reads grant, complete control packet, seed and proof before per-case owners. Root initial-loader admission remains external. Include this lifetime in explicit IO ownership, not case FD totals. |
| cached_candidate, controls.py52 | Authenticates exact full Source8 modules, physical membership and reviews before executing cached protocol/controller. Its admission reads are distinct from later candidate intervals. |
| admit_seed/unit_input, context_adapter.py209/247 | Reads exact original baseline/manifests/facts. Q245 requires all original operands, Q246 requires setup descriptor enrollment. |
| prepare_direct_unit, context_adapter.py261 | Only copied untrusted facts/raw projections mutate. Real fixture before/after writes and original reads currently omit the case audit. |
| prepare_case, context_adapter.py470 | Explicit original inputs, acyclic controlled manifest/containing-record closure and disk rereads remain substantive. Its pre-alias IO needs the same concrete owner. |
| FileAliases construction and interval, context_adapter.py309 | Constructor reads precede activation. Actual read-only candidate os/io opens, real closes, stream/restoration errors and fstat qualification are tracked during activation. No source/helper/proof rewrite is permitted. |
| invoke, controls.py88 | Calls actual Source8 factory/returned predicates and both meaningful facts helpers. Final-unit raw reads occur inside FileAliases, while source preparation occurs earlier. No fake evidence return or source/global/closure replacement is used. |
| attempted_case, controls.py259 | Same required case owner spans candidate error, restoration/FD observations, result and failure receipts. Audited post-attempt IO remains separate from the missing setup enrollment. |
| actual_fault_control/meta_failure_control, controls.py329/377 | Complete same-owner late-meta stage uses real reads/writes and actual immediate first-object/trace tests. Source-closed Q231 does not imply execution. |
| P1 and aggregate summary callers | Dedicated protected actual P1 path has no aliases and requires the complete genuine prior proof. Fresh summary owner protects final audited publication. Neither is executed. |

## Context, applicability and remaining gates

The loader binds actual Source8 controller61089990, manifest0d8590b3, independent review5bc33fdb and inherited factory base107f6be2. Genuine factory consumers use the actual six-context-object factory. Pure direct scopes require null factory. Both actual meaningful facts helpers have genuine source consumers, while their controlled arguments are explicitly untrusted and cannot replace wrapper/Root authority.

Old14 history, applicable13, old inferential full-positive INELIGIBLE_UNEXECUTED, semantic companion and new17 observed-final duties remain explicit. The genuine new Root41 declarationc3cb02ed exists but is not a control grant, complete v2 context, negative proof or P1. Full positives remain blocked until all authentic source/producer/resource/correspondence prerequisites exist. Partial eligible subsets cannot claim omitted applicable cases or all14 historical full controls passed.

All166 applicable keys, old7 fault keys and new16 meta keys need actual independently adopted results before final genuine P1. Source8's unchanged full qualifier and complete original history remain. No fake Root declaration, genuine proof mutation, hash cycle, automatic production/source/build authority, provider completion or final sprint credit is supplied.

The exact report prose gate completed with0 violations. This review ends with the report and contains no remediation.
