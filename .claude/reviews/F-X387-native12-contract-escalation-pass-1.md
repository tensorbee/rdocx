# F-X387 Native12 Q262 contract escalation pass1

## Disposition and authority

The independent contract investigation is complete. Q-S961-INT-262 remains unresolved after two failed repairs. No third code cycle is authorized until Root adopts the concrete contract and qualification sequence below and records the responsible sole implementer in the existing progress record. This is design investigation by a separate agent, not another implementation pass, a source-zero verdict, feature approval or runtime permission. No new finding ID is needed for the additional error-description routes because they violate the same complete first/later custody invariant.

Read Native12 HANDOVER first. Current monitor is `/private/tmp/s961-f387-characterization-controls-proposal12/native_monitor.py`, SHA-256 `ecd7eff98de762a27892b7e47e121bc2f3a0e63d2f89a13f4135bb5c43b5ec1d`, 89246 bytes. Packet manifest is `1e2b99ac6bf238b34cb783f6e4f3563b63cdaa59edff030f6945d49f7a460a50`. The completed independent Native12 source review is `.claude/reviews/F-X387-native12-bootstrap-source-pass-1.md`, SHA-256 `86877490a9441a0b3f2573b17be2855be7656dc8f91226c1e901711479de642e`. Native10 report2c70a47a and Native11 reporte809ab46 remain the original finding and first failed repair. No observed runtime failure, semantic RED, resource leak or kernel fault is inferred from source tracing.

This investigator read the current monitor in full, invariant/caller/protocol records, control definitions and all three completed source reports. Only read-only text and metadata inspection preceded this leased report. No candidate parse, AST, import, function, control, process, OS, sampler, Cargo or source patch occurred. The investigator did not author Native10, Native11, Native12 or their controls.

## Why the two repairs missed the invariant

The original contract requires actual first E and its saved origin plus every later fatal occurrence through final publication or live containment. Native11 improved the owner but split it at a finalizer and deduplicated by exception identity. Native12 fixes those cited mechanisms. Its owner capture/transfer at monitor:62 through :92 and shared record finalizer at :441 through :459 are relevant improvements.

The remaining defect comes from treating diagnostic observers as a separate best-effort island. bootstrap_contain receives the real owner at :746 but ignores it, builds representations at :749 through :752 and discards any actual later error at :759 before an indefinite hold. The actual callers at :787 and :808 cannot recover that error because containment does not return. Existing B18 through B21 at :519 through :608 exercise record-close and occurrence custody, rather than this separate final bootstrap hold. Adding another argument or isolated catch does not close that caller gap.

The same invariant also reaches description helpers. error_fact at :37 through :42 suppresses actual str or traceback formatting errors. NativeFailureOwner.document calls it at :99 through :101. WorkerHelperContext.facts calls it for restoration errors at :743, and publish_worker_result calls it for legacy bootstrap supplements at :469. A catch around owner.document alone cannot acquire G already swallowed inside error_fact. These routes belong to continued Q262. ParentMonitor also uses error_fact at :1044, so globally changing the legacy helper would silently change a separate preserved contract.

## Complete consumer boundary

Every source citation in the remaining sections refers to the exact Native12 monitor above. Future successor line numbers must be re-established after the patch.

| Consumer | Current actual entry and callers | Required contract |
| --- | --- | --- |
| Real worker | owner created :1197, preflight and operation :1202 through :1254, required result :1256 | One actual owner from preflight through operation, diagnostics, final close and any hold. No approved output directory is invented after refusal. |
| Helper module hold | worker_helper_bootstrap :762 through :797, actual hold :787 | Earlier E, actual restoration R and later diagnostic G all remain in that same owner while exact module membership is unresolved. |
| Source6 wrapper hold | worker_bootstrap_from_source :800 through :809, actual hold :808 | Known native propagation transfers occurrence records. An unresolved actual descriptor never becomes closed because packet authentication or an error message completed. |
| Returned descriptor hold | native_fd_contain :138 through :162, close/enrollment callers :187/:218/:220/:230/:287 | Original returned handle, entry and actual disposition remain authoritative. Pending observer/stderr objects survive even if owner recording itself fails. |
| Required worker publication | publish_worker_result :462 through :490 and record :441 through :459 | Direct representation faults are new occurrences, native IO propagation is transfer, original E remains first and all later faults remain fatal. |
| Standalone IO | default owners :295/:317/:352/:383/:401/:417/:442/:802/:939/:957 | Each whole standalone operation selects one coherent owner. A supplied owner is never replaced at a close or hold boundary. |
| Bootstrap control holds | :902 and :916, current campaign history :815 through :825 | A hold entered without an owner must normalize actual first/history once before diagnosis. Expected target failure and unrelated control failure stay distinct. |
| Description and facts | error_fact :37, owner.document :98, context.facts :739, result supplements :469 | Worker-owned descriptions cannot swallow actual G. Parent-only legacy descriptions retain their separate historical behavior. |
| Parent observer | ParentMonitor :1033 through :1194 | Explicitly excluded from worker unification. Preserve the complete historical block, Q238 identity/deadline policy and current qualification debt. No new parent approval follows. |

## Proposed concrete contract

Root should adopt C1 through C9 together. These are private tooling contracts for a separately reviewed successor. They do not change the product F387 design, approve that draft or authorize any source application.

### C1, owner selection precedes fallible diagnosis

Keep the existing concrete NativeFailureOwner. bootstrap_contain may retain its compatible first/tb/phase/error_owner operands and add only the explicit finite UNIT control operand needed below. If a caller supplies an owner, use that exact object. If none is supplied, select an already attached concrete owner when valid, or create one local owner and acquire the actual first object, supplied original traceback and actual legacy occurrences before representation. Do not attach a fresh owner over an existing history. A failed owner lookup or attachment is itself retained before further description.

The original first error and saved traceback remain separately reachable in the holding frame even when owner bookkeeping fails. Known native propagation uses absorb/transfer and preserves actual occurrence-record identity. A direct new raise, including the same E object at a later origin, uses capture-new. Repeated transfer is idempotent for actual occurrence records and does not suppress a genuine later raise.

### C2, actual occurrences are authoritative

Retain actual object, saved origin and phase before str, traceback formatting, exception attribute reads, facts, JSON or encoding. Never replace R with repr(R), a note or a Boolean. Never deduplicate by error identity, message, tuple value or equal-looking traceback text. The first E/tb pair does not change when later failures occur.

Every handler that can enter the hold first saves its caught G and original traceback in protected local references, then attempts complete-owner capture. If capture raises H, retain G and H with their saved origins in the holding frame, mark owner observation unavailable and do not restart the failed diagnostic. This is retained failure, not successful event enrollment or complete serialized history. No universal allocation-failure survival, kernel-memory guarantee or global resource census is claimed.

### C3, strict worker descriptions and explicit unavailable fields

Introduce an owner-aware worker description path within the current file, with actual consumers in owner.document, WorkerHelperContext.facts and worker-result supplement rendering. Either extend the existing helper with an explicit worker-owner operand while preserving its legacy default, or use one concrete worker-only helper called by those consumers. Root should select one approach before the patch. No new module, framework, trait or public API is needed.

The strict path catches actual message/traceback G only after saving it, records G in the same owner and marks that field unavailable. It must not call the failed str or traceback operation again. Minimal fallback facts use already retained numeric object/traceback/occurrence identities, phase and availability flags. They do not invoke exception descriptions or arbitrary exception attributes.

Rendering a snapshot must not omit G appended during rendering or iterate an ever-growing list of self-generated formatter failures. Use a bounded descriptive attempt followed by one minimal snapshot of every actual retained occurrence. If that minimal snapshot fails, keep its actual failure and enter the hold without claiming complete diagnostic output. Source review must explicitly reject both silent loss and unbounded recursive description. ParentMonitor and its legacy helper results remain preserved and separately unqualified.

### C4, diagnostic publication has an explicit finite outcome

The hold entry records fatal unresolved custody before any optional publication attempt. It makes one bounded rich diagnostic attempt and, only if the reviewed policy permits it, one minimal fallback attempt that does not repeat failed descriptions. Each stage has a named phase: owner/facts observation, descriptions, JSON, encoding, size qualification and stderr write. Their actual failures remain in the same owner or the protected pending references from C2.

The existing 1048576-byte bound remains. Oversize is a real failed-publication disposition with an actual retained error and observed byte count, never a silent skip. A returned write count of zero or less is an actual nonprogress error, never a normal break. Positive short writes continue only over the same bounded byte buffer. A partial prefix does not prove a complete frame. Write failure is not retried into unbounded output or reinterpreted as successful publication.

The final retained owner can contain G arising after the last successfully written byte. That does not make the earlier raw bytes a complete serialization of the final owner. A publication-unavailable marker and actual raw/tool evidence must retain this distinction. No output frame supplies Root adoption, release authority or resource closure.

### C5, actual containment does not depend on diagnostic success

Real unresolved module/descriptor ownership enters a live hold after every diagnostic outcome. The hold retains first E/tb, the exact owner, pending observer errors and original resource/module anchors. It neither returns a healthy result nor clears a roster to obtain one. No process exit, later fixture cleanup or readable partial file upgrades the failed target.

Do not permit an unplanned diagnostic error to select a UNIT escape. If a hold wait itself raises, preserve that actual failure and keep the target unqualified. A fatal runtime termination cannot be advertised as retained live custody or successful closure. Root's actual parent wait/resource observations remain separately required. No additional signal, KILL, unknown PID or security change is granted by this design.

### C6, controlled UNIT interception follows the real hold boundary

Use the existing explicit NativeControlFault style with a closed list of named cases and stage operands. No global, function, sys.path, Popen, physical argv or ambient module rewrite may fabricate a frontier. A declared control can observe the actual failed owner only after the real consumer has selected it, retained actual earlier/later faults and reached the actual hold decision.

Interception is allowed only for that case's exactly expected errors and concrete known fixture identities. Unexpected representation, capture, write, assertion or cleanup failures remain failed controls. A case deliberately exercising a diagnostic failure must name that precise expected stage and retain the actual G before interception. The same failure in another case cannot borrow its escape permission.

### C7, independent fixture cleanup cannot repair the target retrospectively

The outer control records the expected original E/tb before assertions. It independently restores only its own exact module replacement or closes only its known actual returned FD after identity qualification. Cleanup runs unconditionally for those known fixtures. It records actual close returns/restoration and immediate same-handle qualification where applicable. Unknown or changed ownership remains contained, with no arbitrary retry or guessed deletion.

The intercepted target owner remains fatal and retains its unresolved-at-containment history after successful fixture cleanup. Resource-safe fixture cleanup and control success are separate from target acceptance. Do not publish a fabricated wait, PID, error object, close or fresh Root seal.

### C8, predecessor scopes remain unchanged

Preserve all current B01 through B21 recipes, original observer27requirements/28variants, ParentMonitor/Q238 block, source/helper/prose pins, target60, worker120 and native identity/signal rules except truthful successor namespace changes. Reconcile affected observer fixtures explicitly for changed private event/FD representation. Old Native6 actual54 results and their genuine adoption remain predecessor-only. They do not qualify a new owner, caller, bootstrap, ABI, OS, sample, C2 or feature edge.

### C9, the source handoff must make the contract reviewable

Before patching, the sole author records the adopted C1 through C9 contract, exact Native12 before-state and complete caller inventory in the existing progress record. The author preserves the frozen packet and failed review, implements only a new private successor and provides full forward/inverse source correspondence, current program/fragment pins, explicit control matrix and truthful unissued templates. Root owns any canonical plan or shared-record change.

The author must disclose which strict-rendering approach Root selected, the exact new private callable operands and how legacy ParentMonitor behavior remains unchanged. A different agent then reviews the full current source, all caller paths and fault controls. This escalation report is not that later independent source review.

## Required discriminating matrix

These are proposed local tooling checks, all UNIMPLEMENTED and UNEXECUTED by this investigation. Assign fresh stable control IDs in the successor rather than overwriting B01 through B21 history. Several related stage variants may share one isolated entry, but each retains its own actual result and reached frontier.

| Case | Concrete actual consumer and input | Required observation and wrong implementation rejected |
| --- | --- | --- |
| H1 helper hold E/R/G | Authenticated helper/prose input, actual WorkerHelperContext open, declared earlier body E after owned module installation, actual owned-fixture foreign-slot restoration refusal R, then worker_helper_bootstrap hold with supplied owner | Actual helper caller reaches the real hold with that same owner and original E/tb. Later description G is retained before interception. Rejects testing native_fd_contain instead of the separate bootstrap caller. |
| H2 Source6 wrapper hold | Actual complete authentic Source6 packet IO, explicitly declared wrapper-body E before helper bootstrap, one separately known fixture FD already retained, actual worker_bootstrap_from_source outer hold | Reaches its actual OWNED_FDS branch with original owner and actual fixture identity. Fault seam is wrapper-body UNIT evidence, not a claimed real Source6 read failure. Rejects a copied direct bootstrap_contain call pretending to cover :808. |
| H3 standalone/control hold | Actual failed target first/history passed without an owner through the same hold consumer, plus a case with an already attached concrete owner | One coherent selected owner, all actual legacy occurrences and original saved origin. Existing attached owner is preserved. Rejects replacing history with a fresh empty owner. |
| H4 native descriptor hold | Actual known returned descriptor, real declared enrollment or close fault, same native_fd_contain consumer | Same returned handle and owner, actual failed disposition, later diagnostic G retained. Rejects assuming bootstrap repair also covers the descriptor hold. |
| H5 str and traceback variants | Actual retained error with controlled failing message conversion, and separately a real strict traceback-conversion fault seam in the shared worker renderer | Actual G object/origin/phase survives once, field explicitly unavailable, failed operation not retried, minimal history includes G. Rejects legacy error_fact silently swallowing G. |
| H6 owner/facts/JSON/encoding variants | Explicit named fault at each real worker hold diagnostic stage after actual E/R custody, including owner.document and context.facts consumers | Every actual G remains live in the supplied owner or protected pending references. Actual phase confirms the intended frontier. Rejects an earlier packet/hash refusal being called a representation test. |
| H7 stderr raised and short-write variants | Actual bounded diagnostic write consumer, declared error after an actual positive returned write where required, plus a healthy short-write completion case | Retain actual later write G and exact returned counts/raw prefix. Partial output is incomplete. Healthy short writes alone complete. Rejects treating any first write as complete publication. |
| H8 zero/negative/oversize variants | Exact real diagnostic limit/nonprogress branches with explicit controlled returned-count or size operands | Nonprogress/oversize becomes a retained failed-publication observation and target remains held. These operands are UNIT semantics, not fabricated kernel write returns or an observed OS quota failure. Rejects silent break/skip. |
| H9 later same-E origin | Earlier E and a genuinely later raise of that same actual object at a diagnostic or cleanup stage | Original first traceback remains fixed. Two actual occurrence records retain distinct saved origins/phases. Repeated transfers add no extra failure. Rejects identity filtering in capture or serialization. |
| H10 capture/fallback failure | Actual E/R, explicit diagnostic G, then declared owner-recording or minimal-representation H before interception | Original E and G/H saved origins remain reachable in the held frame, owner/publication availability is honestly false, no recursive retry. Rejects trusting a failed registry or formatted note as custody. |
| H11 combined publication/close | Existing real shared worker result E/R/record-close F, followed by the new strict diagnostic path | Same owner retains original E/R/F and any new G before hold, with real required record IO and independent known-fixture close. Rejects fixing only bootstrap while regressing B18. |
| H12 compatibility and cleanup | Fresh helper positive, ordinary standalone IO, current B01 through B21, exact parent-block comparison, and deliberately failing outer assertion/cleanup | Healthy behavior remains healthy. Unexpected control failures fail. Parent historical bytes/policy remain preserved. No completed target or resource proof is invented after fixture cleanup. |

H1 requires real context open/restoration and the actual worker_helper_bootstrap caller, not only WorkerHelperContext.close. Its E/foreign-slot seam must be explicit and retain exact owned objects for independent restoration. H2 must not claim to inject an authentic Source6 read failure when its actual body seam occurs after successful authentication. Normally a failed enrolled close already enters native_fd_contain before the Source6 wrapper can return, see :187/:218 and :808. A control that cannot reach the promised caller without changing globals must be redesigned or left pending, never relabelled passed.

For faultable JSON/encoding/write operations, the author must specify whether the exact operation is actually performed before a declared controlled fault or whether a narrow UNIT operand supplies the unusual return. Those are different evidence classes. Neither supplies a kernel/OOM/ABI/OS observation. Fresh source review must assess the real branch and the meaning of each seam before execution.

## Required sequence and responsible handoff

1. Root records Q262 as needs-design with this exact escalation report, current frozen source, failed-review identities, contract choice, sole recipient and role in `.claude/scratch/F-X387-progress.md` and existing run state. The recipient is investigating until Root adopts the contract. No third source patch starts before that adoption.
2. Root selects the concrete strict worker renderer/default compatibility approach and adopts the complete caller/hold contract. A distinct normal author becomes sole writer of the new private tooling successor only after the previous writer has stopped. There are no changes to product implementation or feature status here.
3. The author supplies the complete successor and concrete H1 through H12 recipes with preserved B01 through B21 and honest scopes. A different independent reviewer checks the full source and actual intended frontiers to zero defects, zero smells and zero nitpicks. Report-only reviewers do not patch their own findings.
4. Root separately qualifies the actual initial caller, interpreter/profile, immutable inputs, secure runtime and source/file admission. Genuine finite grants follow applicable independent adoption. Source-zero or this contract report cannot mint that authority.
5. Execute the meaningful retained Native12 counterexample against exact predecessor source only if a separately reviewed lawful caller/seam can reach it without patching that predecessor. Otherwise retain the source counterexample as counterfactual tracing and state that semantic RED is unobserved. Never fabricate RED from setup failure or a different guard.
6. Run the successor's exact local helper/hold/control checks under the finite grant. Preserve actual raw/returned-FD/restoration/outer wait/tool/error histories and every individual reached frontier. A different reviewer assesses those actual results, then Root separately adopts their finite scope.
7. Only after applicable owner/bootstrap and observer qualification should Root consider the separate ABI/OS/sample/C2 diagnosis and later broader F387 characterization. The original C2 timeout cause remains unknown. All final Native/product/provider/installed/Word/hash49/CI/SemVer/sprint gates remain pending. This escalation supplies none of them.

Review ENDED. Continued Q262 remains open, with no additional finding ID and no source or runtime approval. Return the sole canonical report lease. No source continuation, grant issuance, control or remediation follows inside this investigation.
