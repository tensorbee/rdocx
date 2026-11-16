# F-X362, current metadata and necessary pair contract, pass 1

**Reviewer**: actual Codex agent `/root/contract_362_fresh`, a fresh nonauthor of the lower implementation, identity API, historical carrier, Native pair and loader proposal.

**Reviewed**: the current private lower metadata increment, one existing file with575additions and5deletions including tests, and the proposed two-file Native/Field necessary-pair adaptation. This is a bounded implementation/conformance and affected-contract review. F362 remains draft. It is not a full story microscope or eligibility approval.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Exact inputs and independence

Canonical prefix is82bd7db7fb20be817e4a042784e80995d3faab3a on sprint/s96.1, clean at review entry. INPUTS.json is `/private/tmp/s961-f362-current-pair-review-input1/INPUTS.json`, SHA-256 c388a7cb183a2a2cbe0b85a2502c3d5144287cea56998aa522182b8f198b9ce2. Independently authenticated all10639sealed paths at entry and immediately before writing this report, with zero drift.

The actual lower source is document8894d399e54d861fc7ce0f319b816b4b5c28f1eed93e0a9d3f445715c379d83d and text956b0a31 in the private effects-current1 tree. Every one of507packet members matches size and SHA-256, manifest a341bd55d96f64ada4d4a930afa98caf7a3a2cca58c2270b5361217ad7bc3d89. The necessary Native pair proposal is the sealed three-member readiness packet08b98f63, recipe6bd1c344. Canonical Native6ba15d67 includes F371. Its changed registry tail does not alter the actual model gateway, direct reader, loader or Field caller signatures inspected here. Proposal line numbers after that tail differ by four from canonical, which this pass reconciled against actual call sites.

Consumed the independently reviewed public identity direction ecc06a2d as attributed prior evidence. I did not impersonate that reviewer or freshly approve its earlier authors' work on their behalf. Historical pair1 compiler failure and pair2 results remain historical. No Cargo, runtime replay, target access, Source change, status change, Git mutation or helper write was performed. Only this report is written.

## Defects

### D1, the accepted legacy lock-order preservation premise is reversed

`/private/tmp/s961-f362-effects-current1/tree/crates/rdocx-oxml/src/document.rs:7748`

The port explicitly acquires Source read_facts before evaluating reads.lock at7752. The original code instead assigns Some(mem::take(reads.lock())) into the dereferenced Source guard at `/private/tmp/s961-f362-effects-current1/CURRENTmetadata1/BEFORE-document.rs:7691`. For a Rust assignment, evaluation of the assigned value precedes evaluation of the assignee. Thus the original evaluates the local reads lock/take before the Source lock, rather than Source first. This is the language's specified order. See [Rust Reference, assignment evaluation order](https://doc.rust-lang.org/reference/expressions/operator-expr.html#r-expr.assign.evaluation-order), accessed2026-11-16.

The code consequently changes the established lock acquisition and expect-evaluation sequence. Yet `.claude/plans/F-X362-design.md:269` and `/private/tmp/s961-f362-effects-current1/CURRENTmetadata1/HANDOVER.md:25` explicitly accept this change as preservation of the original sequence and poison priority. That acceptance premise is false. This follows the INT's recorded reconciliation, rather than unauthorized worker scope drift.

The ordinary parity tests at document.rs:15017 compare the two new shared-helper routes on healthy locks. They do not observe the old assignment order or establish the claimed poison-order preservation. No reachable public deadlock, paired poisoned-mutex input or changed ordinary Result has been demonstrated by this review, and none is claimed. The defect is the exact ordering contract and its contradicted acceptance evidence, not an invented runtime reproduction.

Resolve the intended preservation against the actual original RHS-first semantics in a separate remediation phase. Correct the current authoritative claim and append an attributed correction to custody without rewriting immutable evidence. Authenticate the revised source and affected local observations before another independent pass. Do not retain Source-first merely by calling it the original behavior.

## Smells

0 smells within this bounded scope.

## Nitpicks

0 nitpicks within this bounded scope.

## Other examination results

- Correctness and contract: the checker at private lower document.rs:7691 preserves check_source before token comparison. It neither mints nor restores facts, roles, input or allowance. Successful joint and legacy reads share the same parser, Field publication and ordinary-fact path. Joint-only installationArc creation and legacy None are explicit. Paragraph/notes replacements at7803/7853 clear identity, and comments uses a fresh Default record at7191. Failed Result paths precede successful fact installation. No additional finding beyond D1.
- Panics and costs: the identity-returning reader's expect follows its fixed true selector. Existing poison expects remain, subject to D1's incorrect ordering claim. One joint installation allocation, operation Weak bookkeeping, Source/model weak control-block retention and possible COW dissociation are disclosed as ordinary costs. There is no OOM recovery, allocation-total, ABI, RSS or timing promise. No additional finding.
- OOXML and authority: the production from-read writer remains unchanged. No new serializer, schema order, accepted grammar, Source admission, Field registration, paid body writer or resource grant appears in this metadata increment or the proposed pairing scope. Identity true is explicitly insufficient model/frame/resource authority. No finding.
- Structure: the shared concrete reader has two real consumers. The token is Clone-only with private fields and no root re-export, constructor, Default, Eq, getter or binding. The proposed same_allocations method combines actual model and Source correspondence, rather than forwarding a permission query. No new trait, generic, module or policy framework is proposed. No finding.

## Native proposal and caller closure

The concrete pair and signatures at readiness RECIPE.md:20-44 describe necessary association only. Direct read_document returns the single newly wrapped DocumentModel, while fragment handoff filters the actual model/Source allocation pair. The nine production read_document consumers are present: Native18017,27988,28074,29152,29223,29335 and Field6766,6920,6959. All currently wrap the raw result or converge on one wrapper. The set-story branch at Native18017/18062 requires its explicitly described mixed-branch adaptation, retaining debug comparisons through a borrow and disclosing any changed allocation point.

The scoped loader at Native30122 performs the actual fresh read, while kept/hinted branches remain distinct. Existing opening_pair at30429 shares one model allocation with parsed opening state. The proposed optional output is published only after whole-loader success and is initially None at the actual Field5864caller. The actual produced-source binding check remains before the reader. Later style or related-part failure must retain old lower effects without emitting a new Native pair. Field5879 is the concrete from_fragment_read handoff. Tests and all private literals need the listed mechanical adapters, not old whole-file transplantation.

The original DocumentModel gateway at8324-8385 shares immutable clones and crosses Arc::make_mut for mutable descent. Proposed current unique/shared/no-op/away-back, equal independent model, wrong Source, family replacement, late loader failure and weak-expiry tests discriminate the stated contract. They remain proposed current Native tests. External package or namespace/frame changes can preserve allocation correspondence. The recipe correctly leaves current installation, package/frame, selected owner, Field role and both ledgers separate. No independent additional Native proposal finding was found. That result is not compiler or runtime qualification and does not waive D1.

## Evidence assessment and disposition

Inspected actual assertions, compiler artifact and all26wait receipts. Check/build/list outcomes are distinct from semantics. Artifactf41bdc09 is fresh:false. The six new identity functions and four old controls pass. The prepared eight-cohort aggregate passes its declared assertions. The unprepared aggregate remains101 with three passing consumers and one generated PAGE later body-producer refusal. All26children have actual waits and no timeout. Controller0 records the selected functions, not an all-GREEN gate. The mutation-with-token-current test at private document.rs:15072 is a deliberate non-certificate discriminator. Equal serialized models/publication vectors/family shape do not establish all private ledger equality.

No bounded direction approval or Source grant is supplied while D1 remains. Full F362 contract, sufficient physical inventory eligibility, actual Native pairing implementation and current tests, physical202/factory0, A1-A12/B1-B4, mutations, strict checks, HLD03/04/10, formal claim/integration/LOCAL and final Native/Source/resource/binding/Python/CLI/WASM/Word/hash49/CI/SemVer/F286/RSS/timing/fullverify/review/delivery remain pending. Physical294/590 and historical22PASS/1FAIL cannot replace the hard physical assertion.

The pass ends here. All canonical and private review ownership is returned to INT. No remediation or confirmation pass has begun.
