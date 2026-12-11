# F-X346 nonempty result contract pass 1

Independent bounded contract review. Ended 2026-11-24.

## Result

Defects: 1. Smells: 0. Nitpicks: 0.

The current selected contract does not close the delegated run-child observation needed to establish genuine NoOwn/NoMarkers for a nonempty result. Source authority must remain withheld until the specific completion handback is defined. This is a contract finding, not a demonstrated product defect or executed test failure. The shown-result, unsupported-property and late-parent-error controls are all UNRUN.

## D1, run-action classification does not cover delegated consumed events

Primary citation: `.claude/scratch/F-X346-nonempty-result-next-step-design-20261124/PROPOSAL.md:18`. Related completion promises are at `PROPOSAL.md:22` and `PROPOSAL.md:24` in that same packet.

The proposal selects the existing outer RunChildPlan event loop, treats Text and DeletedText as scalar constructions and relies on the absence of accepted typed Field construction in primitive/raw-only outcomes. It names Properties, Drawing and AlternateContent-with-Drawing as unavailable, while forbidding another classifier, source scan or replay. It does not define a producer handback for the nested events consumed by the actual text reader, or an exhaustive conservative action policy that keeps those unobserved events unavailable.

Actual source shows both Text and DeletedText calling `reader.read_text(name)` before constructing the scalar. See `.claude/scratch/F-X346-nonempty-result-next-step-design-20261124/excerpts/T10466-10535.txt:13` and `:46`. The supplied locked Reader implementation delegates read_text to read_to_end and returns the full raw interior span, including markup. See `.claude/scratch/F-X346-nonempty-result-defining-inputs-20261124/READER-TEXT.txt:9` and `READER-TO-END.txt:11`. The read_to_end macro internally consumes events, tracks nested elements of the same literal end name and ignores other successful events. Those events do not return to the CT_R outer dispatch. See that supplement's `READER-TO-END-MACRO.txt:31`, `:37` and `:49`.

Consequently a successful Text/DeletedText action does not by itself prove its consumed source was text-only or marker-free. Success of the old scalar decoder is not a newly defined semantic marker/custody witness. The parent result loop only sees the enclosing retained run, so observing its interval does not close this delegated gap. The prospective positive's known fixture bytes cannot supply a production proof, and the proposal explicitly rejects possible_nested as completeness evidence.

The taxonomy also establishes only that raw outcomes do not construct a typed Field. RunChildAction uses Raw as the fallback for unrecognized Word and non-Word children, including names not enumerated by its primitive cases. That is not itself an event-derived NoMarkers certificate. See `.claude/scratch/F-X346-nonempty-result-defining-inputs-20261124/T-RUN-CLASSIFIER.txt:25`, `:37` and `:47`. This does not assert that every retained raw descendant is an accepted marker. It identifies the missing explicit domain/disposition decision required before treating raw preservation as complete no-marker evidence.

Recommendation: define the exact existing-reader producer/handback for every subtree consumed outside the outer run dispatch, together with the precise conservative action/domain table. The witness must either establish completion from that actual consumption or mark the unresolved route Unavailable and retain full-parent debt. A Text label, returned CT_Text, absent typed Field, known fixture, vector size or lexical candidate check cannot substitute. If the existing delegated interface cannot deliver that witness while retaining the old parser/error/allocation schedule, stop at that exact callable boundary and obtain a separately reviewed minimal amendment. Define and pay any genuinely added work before it occurs. Retain the real plain-text positive as a mandatory prospective criterion and include an actual nested-consumption discriminator. Do not silently accept arbitrary raw/text subtrees or silently drop the positive by marking all nonempty results unavailable.

## Authentication and read scope

Read HND first, then all16 ordinary members of `.claude/scratch/F-X346-nonempty-result-next-step-design-20261124`, manifest SHA-256 `e933c234a30c338772c9606928c86b0fd61843b0435b227486354052526f552e`. Authenticated all four direct pins at initial consumption and independently reproduced all ten supplied numbered T excerpts from frozen Td970. The sole-plan pin was an exact read-time identity, not permission to read the whole history.

Read and authenticated all6 ordinary members of `.claude/scratch/F-X346-nonempty-result-caller-inputs-20261124`, manifest SHA-256 `ec4f22f82bd158fcafd5de179e25895b510b609d3ba5dfcaba1f1518ebd81ae6`. Independently reproduced its three exact numbered import/caller/D-test extents against the supplied frozen source identities.

Stopped before source expansion and requested the exact classifier, delegated reader and caller/stage definitions. Root then supplied `.claude/scratch/F-X346-nonempty-result-defining-inputs-20261124`, whose15 members authenticate under manifest SHA-256 `33613df577e9ae989e534f7b26e34b5ee18d6cf5c91ccf05df36283a89b542c2`. Read only its numbered exports, index, literal census and ordinary primary-source identity receipt. The quick-xml0.41.0 lock/archive/member equality belongs to Root's receipt. No registry source or archive was independently opened or followed by this reviewer. No recursive imports, callee bodies, SDK, actual source tree, target, artifact, executable, Native surface, held worktree, controller, helper, runtime, compiler, parser, formatter or network was accessed. Only this report was written.

## Coherent retained requirements

The two present empty-result gates are correctly distinguished: the flat body currently supplies retained/NoMarkers only for empty bounds, while the finisher independently requires an empty simple cache. The proposal requires actual producer evidence before either gate can be relaxed. It does not treat removing one guard as completion.

The proposed private raw five-to-six and property six-to-seven operand shapes preserve Result<CT_R>/Result<Self>. The added optional pair carries staged monotone unavailable debt and a reborrow of the same ledger. No new public API, trait, generic, model wrapper or second ownership registry is selected. The owned stage scalar remains attached to the actual captured source/owner receipt, initial bounds and acceptance until the existing single stage move. Ordered/nested constructors remain Unavailable.

The three-input joint finisher keeps physical member siblings while preserving required result debt for Unavailable and unresolved Deferred. Suppressing the own query cannot turn that debt into NoOwn or a healthy parent. The existing retained append, marker checks and source-unavailable propagation remain required. This is a coherent explicit constraint at proposal26, not qualification of those future source changes.

The new work schedule is expressly prospective: observing entry32, added run observation16, parent interval/disposition32, successful run-scalar acceptance16 and stage-scalar writing/moving16. It uses the original capped ledger, preserves existing fees and forbids reset/refund. Refusal must precede optional work, set sticky exhaustion and retain unavailable debt while the old parser continues. Coordinate/size failure uses first Pending. Old parser, display, summary, Field retention and mapped-register errors retain priority before optional delivery. Ordinary None must do no added observation or bookkeeping. Actual source layout, any changed allocation width, all fee coverage and None schedule remain mandatory implementation checks. D1 must be resolved without treating unobserved delegated work as free or already covered.

The known raw callers and property facade/forwarder are supplied with exact contexts. The content-control caller imports actual CT_R and can receive only a mechanical final None under the conditional supplement. The two named D tests have reserved finalNone exceptions with unchanged assertions and inputs, still unused. The three-file literal census is explicitly not a global alias/cfg proof. Complete caller readiness therefore remains a pre-source gate, not a result of this contract review.

The shown-result positive requires the same returned Field current/cache/reset/source identity and the actual row/Owned offsets. The retained nonempty-property case must keep old semantic success while exposing required unavailable coverage. The late parent old-error case must prove earlier result staging and later error in the same operation, without prefix substitution or partial export. Its visibility remains a stop condition if not callable. None of these prospective cases is accepted merely because its intended assertions are specified, and healthy Pending does not establish prior metadata-Pending precedence.

## Remaining authority

Current41 PASS on Td970/master223 is separately retained finite evidence. It does not run the nonempty cases. Original16 and both supplements remain immutable. No source lease, production change, unsupported admission or completed funding follows from this pass. Full canonical, typed, child, general named-intrinsic/Q675, F353 generic input, F362 provider/LOCAL, Native, formal and final obligations remain open. Root owns registration and remediation of D1 after this ended report.

END
