# F-X362, read identity implementation and evidence aspect, pass 1

**Reviewed**: The bounded identity1/identity2 private lower document implementation against the recorded draft signatures, including parser/install ordering, lifecycle and preserved execution evidence. No code or test execution in this pass.
**Verdict**: 0 defects, 0 smells, 0 nitpicks within this bounded aspect.
**Independence**: Codex contract_334 did not author the identity1/identity2 implementation or tests. This reviewer previously contributed the read-only type/signature proposal. INT explicitly narrowed this pass to implementation/evidence conformance. It is not independent approval of that earlier proposal, API design, compatibility or auto-trait acceptance. A different actual nonauthor must perform that contract approval.

## Authenticated inputs

Canonical HEAD is `621c21c0453a19ad368377102b07da93c21862d2`, initially clean. The sealed INPUTS.json SHA256 is `fa2f51af0dfd45465bedd6c5a712d00ccbbca0437f559879778e4f4ec56eb6b3`. All 10 canonical contract/workflow/spec pins and all 358 source pins match. The sole draft plan is `0720bb6ca0358bb0a441b5c0f14b873769858e6a462c2aba0f2114e973c26b93`.

All members of these three packets match their sealed hashes:

- `/private/tmp/s961-f362-read-identity1`, 22 members, manifest `8c435c7bc633a5a03948452624600d4df59259bee8df79c59e48ddcb392a430a`.
- `/private/tmp/s961-f362-read-identity2`, 42 members, manifest `8a7bc2d53b7e2108f18397d4d6b3ef88d5ffd1ff26e95ace906046aa4f62d0e5`.
- `/private/tmp/s961-f362-generated-feasibility2`, 63 members, manifest `ca0b9294e5ef96e35f8a142900d99987ea13db80b6ed24fa75c1d0b31a0f269a`.

Read the required original custody and phase-ended handovers, canonical AGENTS/CLAUDE/WORKFLOW, generated design/microscope adapters, canonical commands, full draft and cited Source-authority context. The prototype is Base8e2b2cf6, not the current canonical lower implementation. Its tested lower document is `8b680adab6fb9726de1ae52e967064e1ddb5bb063224832cc098117d180f3e18`. It must not be transplanted wholesale.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Conformance examined

- The exact jointly returning reader and checker match the recorded draft signatures. The opaque token has only private Weak operation and Arc installation fields. There is no public constructor, Default, attachable getter or authority method. This is source conformance, not API approval. See `.claude/plans/F-X362-design.md:172` and `/private/tmp/s961-f362-read-identity2/document-tested.rs:5749`.
- The shared reader preserves the original check_source, sticky resource refusal, map/admission, actual parser, Field publication commit and ordinary-property publication sequence. Minting is after successful parsing/publication and before installing the returned facts. Failed Result paths do not reach mint/install. The legacy path selects no installation Arc. The new method's expect follows its internally fixed true selector. Compare `/private/tmp/s961-f362-read-identity1/document-before.rs:7639` with `/private/tmp/s961-f362-read-identity2/document-tested.rs:7694`.
- The installation Arc is stored inside the same ReturnedWordRead record protected by the existing facts mutex. The checker first preserves Source operation-membership errors, then compares token operation identity and installed Arc identity while holding that mutex. It does not inspect, fund or reset either sticky ledger. Safe successful reader calls require the same operation mutably, so the returned token corresponds to that successful installation, rather than a later query attached to an older model. See `/private/tmp/s961-f362-read-identity2/document-tested.rs:7672` and `:7732`.
- Repeated joint reads install distinct tokens. Legacy document replacement leaves no identity. Paragraph and notes replacement explicitly set None, while comments replacement uses the fresh Default record. No other existing facts replacement was found. Failed reads retain the prior installation only when the original flow actually retains its facts. Other old mutable parser/registry effects are not certified by token freshness. See `/private/tmp/s961-f362-read-identity2/document-tested.rs:7172`, `:7783`, `:7833` and `.claude/plans/F-X362-design.md:202`.
- The Source itself has no Clone implementation. The exercised Source clone is a clone of its enclosing Arc, sharing one facts mutex. The held installation Arc prevents address reuse while a token survives. Its operation Weak retains no live operation or ledger. The observed drop test checks Source, model, registry and operation expiration while retaining the installation. See `/private/tmp/s961-f362-read-identity2/document-tested.rs:5755` and `:15135`.
- The prototype adds no Native opening-pair flow, factory skip, restored role, renewed allowance or Source enrollment. Current actual intended callers still use source_document. DocumentModel wrapping and same returned model/source/token propagation remain future work. See `crates/rdocx/src/document.rs:11093`, `:30118` and `.claude/plans/F-X362-design.md:206`.

## Evidence examined

Identity1 compiler101 is the preserved owned Box-reference setup failure, with no semantic credit. Identity2's exact one-expression correction is Some(p.as_ref()), with production and old tests unchanged. The successful compiler receipt identifies Rust1.97.1, locked/offline/jobs2, stack8388608, DEV/TEST opt1, its original exclusive target and all5014 before/after guards. The archived executed artifact is `eaea122384f47fea35c3c719c8ba3a32f7755e9f4dfcb20ed7640adde8f1e6fd`.

Inspected actual assertions, positive membership, full per-case log and waited child receipts, not only totals. Six new tests and four affected old controls pass. The parity fixture compares complete serialized models, complete old from-read output, original input state, publication Field/ordinary ranges and facts-family counts. It does not compare every private registry/receipt/role effect. Repeated/legacy/family/foreign/lifetime controls discriminate stale, missing and foreign installations and preserve actual wrong-root errors. Successful paragraph/comments roots cannot first receive a document identity through the admitted document grammar, and the tests do not manufacture that premise.

The unchanged Q-F362-B2-CTX1 lower consumer still has nine successful consumers and one normalized-source plus notes-replacement refusal inside its passing ten-cohort test. Both old lower factories succeed with equal590byte output in every cohort. Notes replacement stales the token and causes Text sticky while Word stays nonsticky in the normalized consumer. Legacy reread also stales the token while its consumer succeeds. Thus staleness is an installation observation, not a generic refusal theorem. Native wrapper counters are explicitly not executed in this lower artifact. See `/private/tmp/s961-f362-read-identity2/identity-new.log:14` and `/private/tmp/s961-f362-read-identity2/document-tested.rs:15203`.

Generated-feasibility2 is explicitly insufficient reuse evidence. It retains one new unused-import warning, an observational pass and the prior physical-reader assertion failure. Its146attempts include50complete pipelines,6first repeat-copy refusals and90later sticky stops. All56reached preparations compare equal, so zero changed-result installs are proved. A current physical identity survives actual resource refusal, and fresh versus retained paths stop at different stages. Neither token freshness nor manual generated Source retention establishes equivalent skipped-producer effects. See `/private/tmp/s961-f362-generated-feasibility2/HANDOVER.md:49` and `.claude/plans/F-X362-design.md:222`.

## Explicit limits and disposition

The observed16byte token handle and reached single Arc::new site support only the stated handle/sharing and source-level allocation claims. Private record padding, allocator headers, total parser allocation, allocation-failure behavior, timing and RSS are unmeasured. Existing mutex poison panics remain existing behavior. No OOM, global allocation or zero-cost parser claim is accepted.

This review does not approve public signatures, compatibility or auto-traits, including the proposed doc-hidden public type's exposure through the existing public document module. Those require a different actual nonauthor because this reviewer contributed the original proposal. No Python/WASM/CLI exposure is implemented or proved. Full API acceptance remains pending.

No current-source port, Native bundle, sufficient physical reader eligibility, first-ingress reuse, role/debit equivalence, skipped-effect proof, current F343/F363 composition, strict scoped gate, mutation campaign, full F362 contract or genuine LOCAL provider gate is closed here. All A1-A12/B1-B4 and named final Source/resource/Native/binding/Word/schema/hash49/CI/SemVer/F286/RSS/fullverify/review/delivery debt remain. Baselines were not run or changed. No Cargo, executable replay, new private seal or file outside this report was written in this pass.

Return control to INT. No remediation, approval or next phase follows this report.
