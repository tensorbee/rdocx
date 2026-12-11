# F-X387 Source11 characterization protocol pass 11

## Verdict and independence

1 defect. 0 smells. 0 nitpicks.

Source11 still has an interruptible unknown-owner hold in its separate extra3 entry. This continues the Q288 containment and Q289 actual wait-fault custody invariants. It requires a normal preserved successor and another independent source review. No candidate grammar, runtime, resource, application or product approval follows from this report.

I authored none of the current Source11 programs, PreflightIOOwner kernel, partial input driver, keeper closure or author metadata. I previously authored Native18's distinct packet guard and coordinated the prospective nine-field schema with the different Source10 author. I did not author the Source10 or Source11 implementation being assessed. My F394 design author role is unrelated.

P denotes `/private/tmp/s961-f387-characterization-proposal11`. A denotes `/private/tmp/s961-f387-restart68-source11-author1`. Every P path and line citation resolves to that exact frozen packet. I read HANDOVER first and all three operative programs in full: 2,029 lines and 129,416 bytes. I also assessed their literal shared kernel, current templates and control contracts, whole source directions, preservation, keeper closure and qualification limits. Only this assigned report was written. No candidate parse, AST, compilation, import, execution, function, fixture, process probe, Source/Target operation, Root authority, Git, network or cleanup action occurred.

The consumed source-report path was verified before writing. P/apply_same_tree.py:527 requires `.claude/reviews/F-X387-characterization-protocol-pass-11.md`, agreeing with SOURCE11-PROTOCOL-CONTRACT.json's application.real_source_review_path. The actual application report is separately required at P/apply_same_tree.py:565. An absent future review is not a passed proof.

## Frozen composition and custody

The exact manifest SHA-256 is `8bbca3054e61db0e3ed0468b390df216bccfcec7bf9dd70d87083b1b6b07f037`. HANDOVER SHA-256 is `1ccc7c46a76888c0bbfaa26e027be263035771772b1bf630dd764c22bd8bbdad`. Independent metadata checks matched all 4,128 payload files, 170,507,305 payload bytes and 296 root-inclusive directories. Complete membership, hashes, single-link facts and every recorded current file and descendant-directory physical field matched. The manifest excludes itself and the root. Post-seal author root observations are documentary, without substituting for a future genuine Root observation.

| Current whole program | Bytes | SHA-256 |
|---|---:|---|
| apply_same_tree.py | 38669 | 675f19091a05e95a496def3afd0425c2f5802d6377d712248f874da4060b9ed5 |
| controller.py | 34854 | b128d9178ccc2907f8bd395fb370ce3fa2422b7050cf862de9f0b0581e1b569c |
| input_binding_controls.py | 55893 | 367797b440da31d4792ce75b9cd8edd7771284e1540b09402cab5880fd2b0c2c |

The complete preserved Source10 contains 4,024 files including its original manifest, totaling 164,494,502 bytes and 289 root-inclusive directories. I compared original and copied complete memberships and actual full rows with A/PRESERVE-SOURCE10.json. Copied files retain exact bytes, full modes and modification times, with distinct physical identities and separately recorded ownership. The receipt records an actual waited metadata copy with returncode 0. It is not application, actor or runtime evidence. No old physical identity was recreated.

All 25 complete before/after pairs and 50 full forward/inverse directions matched their current files and recorded rows. All 29 actual current path/row occurrences in top-level JSON matched their actual files. The 3,375-byte IO owner kernel SHA-256 `3a38d7a07d29a3d5f468ff5a3b19f3fd79c96f2a65dd0d9c0da7f4aa3a01183e` occurs literally once in each current program. Both keeper fragments exactly equal their bound whole-controller source spans.

Metadata tool 0d5985 returned exit 0 for those checks. An earlier reviewer metadata inspector, 2dc990, asserted because it compared normalized scan rows with preservation rows that additionally contain path and permission-mode fields. The corrected schema-aware comparison passed. That inspector failure was not source drift or a candidate failure.

The whole Rust original remains `23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3`, and proposed source remains `b3930016e846783c2edf19bbf4d0ac37ccf58bf463fd39b91fb6408591b3ed80`. All eleven recorded insertions reconstruct the whole proposed image and reverse exactly. The selected383, ten XML fixtures, test insertion and source directions remain byte-exact to preserved Source10. Metadata tool a52c5d returned exit 0. No Rust or XML parser was used.

## Defect

### D1, extra3 unknown custody can unwind on its wait fault

Primary citations:

- P/input_binding_controls.py:767
- P/input_binding_controls.py:772
- P/input_binding_controls.py:687
- P/input_binding_controls.py:807
- P/input_binding_controls.py:812
- P/PROTOCOL.md:28
- P/ROOT-PRELAUNCH.md:14

The separate directory_delta_controls_entry has its own unknown-resource path. A failed independent restoration of the actual known source fixture mode records the error and sets unknown_other at lines 767 to 772. qualify sets unknown from that flag and marks the operation fatal at lines 684 to 702. Pending or unconfirmed tracked handles and failed boundary restoration can also require that path. After final qualification, lines 807 to 812 emit an optional diagnostic and enter `while True: time.sleep(1)`.

That sleep has no surrounding exception acquisition or non-returning containment boundary. A subsequent actual KeyboardInterrupt or wait error propagates out of the function. Its object and origin are not acquired by keep, and the frame holding the unknown state, tickets, pending handle and fixture restoration history can unwind. The earlier first object and later history do not become a successful closure proof merely because the escaping wait fault makes the control fail. The missing behavior is continued ownership and actual wait-fault custody, not a Green result.

This is a concrete source counterexample: reach an actual failed known-fixture restoration, then an actual interruption of the reached sleep. No signal, fixture, source program or hold was executed during this audit. There is no claim of an observed runtime failure or of an actually leaked descriptor. The existing protocol explicitly requires failed restoration to remain fatal and unknown-held, all later actual errors to remain owned, and unknown resources to stay held at P/PROTOCOL.md:28 and P/ROOT-PRELAUNCH.md:14.

The new PreflightIOOwner.contain correctly catches BaseException from its own wait and acquires the actual event at P/input_binding_controls.py:136 to :140. The partial43 unresolved-input path calls that guarded mechanism at :590 to :593. The extra3 path continues to use its older independent unguarded loop, so adding the kernel in all three programs does not repair this consumer.

Recommendation: extend the existing concrete unknown-owner policy to this extra3 consumer in a preserved normal successor. Retain its actual state, tickets, original first object/origin and every actual wait-fault occurrence before optional descriptions or publication. A wait or diagnostic failure must not unwind the hold or authorize an ambiguous close retry, roster clearing, repaired mode claim, process signal or generic production release. A future independently reviewed discriminator must actually reach the unknown frontier before its real wait fault, without manufacturing resource closure or borrowing a failed earlier phase as the intended outcome. Reuse the existing Q288/Q289 invariants rather than invent a duplicate finding ID.

## Smells and nitpicks

0 smells. 0 nitpicks.

## Complete hold, ownership and finalization assessment

I inventoried explicit waits, containment calls and finalizers across all three current programs, the literal kernel and keeper carrier. The only independent explicit unguarded unknown hold found is D1. The three kernel copies have the same guarded wait. The partial43 entry uses that guarded owner. Controller stages use the preserved ordinary supervisor and retain actual wait qualification, without claiming to prove ParentMonitor or global resource closure.

Each PreflightIOOwner and its named tickets exist before the first open. The owner is retained in the namespace list before IO. The actual returned FD is stored before later observations or enrollment. Actual body/open E and saved origin precede finalization. Each close R is acquired before optional attachment or description. The archive uses one owner with separate output and input tickets, so both known handles receive their original single close attempt before the unresolved-disposition hold. Only returned close marks close_returned. A raised close stays unknown even if a future independent fixture observes that the underlying OS close happened. See P/apply_same_tree.py:50 to :106, :317 to :356 and P/controller.py:305 to :315.

Raw capture retains the first object and saved traceback plus each actual independent occurrence, including repeated same objects. Pending raw fields precede tuple/list publication. A bookkeeping failure retains the pending event and its own origin and enters containment. This is in-process custody within explicit boundaries, not allocation-failure immunity, a global FD census, a complete memory bound or process-exit closure credit. Optional owner attachment occurs only after confirmed own closes. Its actual G is captured before the original first object is raised through builtin BaseException.with_traceback. Those source facts do not qualify an actual close or hold outcome.

Controller keep uses the raw owner before descriptions. Actual description G is acquired before the unavailable row and is not recursively described. Only an explicit stage-to-controller marker skips known propagation of the same first object. Independent later acquisitions are not filtered merely by object identity. Terminal supplemental attachment is guarded and its actual G is captured before controller_owner.finish rethrows the original first error. See P/controller.py:436 to :454, :486, :526 and :557 to :561. This does not retroactively prove an independent same-E fault in historical Source10 or qualify actual main propagation.

Partial43 target acquisition precedes its finally, descriptor observations, module restoration, assertions and result publication. Probe owners retain returned handles before fallible enrollment. Actual tracked close return is recorded before trace publication, and an active unresolved input owner holds before publication. The per-case and entry owners retain actual publication/finalization errors. See P/input_binding_controls.py:523 to :633. D1 separately prevents a clean source assessment of the extra3 unknown path.

## Packet, application and current-path assessment

All three current readers retain the explicit authenticated_packet(packet, expected_manifest, expected_root) interface. Full fresh root rows have exactly nine strict integer fields. Complete declared descendant membership includes empty directories, and every selected row uses that same full schema. Initial and final actual directory catalogs must agree. Optional dot metadata supplies only historical stable identity, while a separate current full root row remains mandatory before and after. Hash, complete file membership, full physical member and single-link checks remain. See P/apply_same_tree.py:197 to :268 and corresponding complete consumers in the other two programs.

Application still requires genuine current Base capture, full canonical tracked-file capture and complete dirty/untracked status, separate full physical fresh assembly and finite independent Root adoption. Selected383 is not the complete repository. The whole eleven-insertion reconstruction, staged bytes/mode/ownership, fresh grant/packet/actor rechecks, one comparison replacement, new O_EXCL receipt and external after catalog remain ordered. Only bytes/mtime/ctime of the two named directories may differ in the application delta. Both requested same-handle fchmod operations remain inside their guarded writer bodies. See P/apply_same_tree.py:488 to :545 and :577 to :628.

The controller's production source_guard verifies actual application adoption before its substantive material guard. The three synthetic source-material cases use the actual material helper with explicitly untrusted owned fixtures. They do not qualify Root adoption or the whole wrapper. Actual application tool/raw/review references and later compiler/resource/runtime authority remain separate gates. See P/controller.py:343 to :367 and P/apply_same_tree.py:547 to :575.

Current application source and runtime review predicates use Source11 paths. Current templates remain false/unissued, their actual review/root/grant inputs null. Shared Source8 logical purpose, receipt, adoption and staging identifiers and the stable source6 input prefix remain intentionally matched protocol identifiers. Historical Source9/10 reports and metadata are not accepted current authority. Q290's current consumed report path correspondence is consistent. This report does not create any missing Root input or approve application readiness.

## Control scopes and remaining qualification

The required45 ID order and family roster remain unchanged. IMPLEMENTED_INPUT_CASES removes only read-error-close and read-close-error, producing exactly 43 selected cases. The actual bootstrap requires both the exact partial and required rosters and denies full45 authority. Partial output has full45_complete false. The two incompatible post-real-close-R reader drivers remain NOT_IMPLEMENTED within S96.1, with no generic escape from production unknown containment. This is accurate missing work, not a manufactured additional finding. See P/input_binding_controls.py:10 to :14, :363 to :370 and :626 to :633, and P/INPUT45-IMPLEMENTATION-ROSTER11.json:4 to :9.

Keeper8 binds exact OLD and NEW keep-body spans, the exact current kernel definitions and a disclosed synthetic lexical owner/import closure. Its new propagation-only companion passes propagated=True explicitly. Whole-controller co_filename and keep source lines are preserved by padding. The eight proposed rows check only their named description/raw-origin behaviors, not real stage propagation, FD/child custody, containment or main qualification. All remain unexecuted. See P/KEEP-UNIT-CONTROLS.py.txt:37 to :81 and P/KEEP-UNIT-CONTRACT.json.

The new IO-error recipes are finite source proposals with no executable driver, actual grants or results. They correctly distinguish OLD E+R+attachment G from NEW's earlier E/R hold, and require a separate confirmed-close NEW schedule for attachment G. Unknown-close targets cannot be relabeled healthy through independent fixture cleanup. Directory27 also has no executable driver or actual result. Extra3 still needs actual root-byte change, isolated unrelated-time and allowed-directory-mode refusals, exact same guard and real mode restoration, in addition to D1 remediation. None of these missing observations is supplied by this review.

The classifier retains five pairs, ten fact inputs, twenty comparisons, two negatives and 34 frames. Synthetic C1 rejection is not a real emitter result. Original20, the eleven missing production-main routes, new wrapper/provenance controls, Base/access/readiness, Q277 modes, Q279 directory behavior, Q280 prefix, Q285 keeper/full-main, Q286 directory substitutions and Q288/Q289 actual error/resource controls remain unqualified. No Source11 candidate or control was parsed or executed.

Native19 and its classifier4 cannot qualify its five missing writer routes, required9, Source11 required45 or any whole application/control resource claim. All 34 bootstrap IDs, 48 outer schedules, three expected-failed inner variants and 26 caller sensitivities remain pending. Distinct ParentMonitor/Q238, observer/OS/ABI/C2, F386 provider LOCAL and ancestry, F387 draft/product Q194/Q195, NativeAll/PythonAll, Word, installed bindings/CLI, 49 hash baselines, CI, SemVer, resource and final sprint gates remain unwaived.

END. Only this report was written. No remediation belongs to this pass. Return the canonical report writer lease to Root.
