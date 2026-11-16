# F-X362, later read-identity API contract, independent pass 1

**Verdict**: 0 defects, 0 smells, 0 nitpicks within this bounded additive API contract. Recommend approving this direction only. Current-source reconciliation, sufficient reuse eligibility and the complete F362 contract remain pending.

**Reviewer and independence**: Actual Codex contract_331_333. I authored the earlier qualified Arc/range Program/Item carrier design/prototype and Native inventory investigation. I did not propose, implement or test the later ScopedDocumentReadIdentity type or its two public methods. That earlier work did not materially shape this distinct identity API beyond exposing the original inventory problem. This pass excludes my earlier carrier design. Reviewer334 proposed the identity signatures and independently examined implementation conformance only. Fresh360 implemented the identity prototype. Neither contribution is impersonated here.

## Authenticated scope

Read the original custody checkpoint-20261114/HANDOVER.md and phase-ended-sidecars/F362-PHASE-ENDED-HANDOVER.md first, then the full canonical draft/amendment, AGENTS/CLAUDE/WORKFLOW, generated design adapter and full canonical command, applicable Source/authority and binding specifications, and prior bounded implementation report b36202ed8e20678107b552cc46fa6b3838a7b7b82881b5c4384dca2d13992799.

Canonical HEAD is dd7a1d446b89570a89b2e1c900d43ad308f3522e. Sealed INPUTS.json is 9ce4b6add93c500446fc74b1429e9da2d6941fb27ad20cf35128a1990a67fa59. All10canonical pins and all358source inputs authenticate, including sole draft0720bb6ca0358bb0a441b5c0f14b873769858e6a462c2aba0f2114e973c26b93. Authenticated every member of identity1,22files/manifest8c435c7b, identity2,42files/manifest8a7bc2d5 and generated-feasibility2,63files/manifestca0b9294. These are private Base8e2b2cf6 producers. Tested lower identity2 is8b680adab6fb9726de1ae52e967064e1ddb5bb063224832cc098117d180f3e18, not current canonical lower source.

No Cargo, executable replay, target access for execution, Source edit, status change, new private packet or seal was performed. The sole write is this review record. Authentication used read-only hashing and source inspection. Existing recorded executions are attributed to their original producers.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Public contract and compatibility

The exact proposed export is rdocx_oxml::document::ScopedDocumentReadIdentity. Existing lib.rs publicly exports the document module at crates/rdocx-oxml/src/lib.rs:10 and does not re-export this type at the crate root. The two methods belong to that module's existing ScopedWordOperation. No new root export, Native facade method, Python/WASM/CLI binding or stub is supplied or approved. The concrete declaration is /private/tmp/s961-f362-read-identity2/document-tested.rs:5749. The canonical signatures are .claude/plans/F-X362-design.md:176 and the matching implementation starts at document-tested.rs:7657 and :7672.

The reader takes mutable operation plus borrowed actual Source and returns Result<(CT_Document, ScopedDocumentReadIdentity)>. The checker takes shared operation, Source and identity references and returns Result<bool>. All parameters are required. There are no defaults, None inputs, numeric units or caller-selected generations. Foreign Source retains OxmlError before any token test. Valid Source with absent, stale or foreign-operation identity returns false. Fields are private. Clone is the only explicitly implemented public trait. There is no constructor, Default, Eq/PartialEq, attachable getter, bytes getter or authority method.

Doc-hidden remains public Rust surface. This is an additive published-crate API direction, not a private-only change. Preserve these exact names/signatures and trait contract in the eventual current-source port, HLD03/04/10 impact and final strict three-host SemVer/package union. Existing source_document keeps its signature and existing callers. The two real intended consumers are TemplateMainSources::read_document at crates/rdocx/src/document.rs:11093 and the scoped package-loader reader at :30118. They justify crossing the crate boundary. Their new model/source/token flow is still unimplemented and receives no approval from this report. See .claude/plans/F-X362-design.md:206.

## Identity, model pairing and concurrency

Minting occurs only after the existing successful parser, Field publication commit and ordinary-property publication, immediately with installation into the same Source facts record. Compare the original source_document at /private/tmp/s961-f362-read-identity1/document-before.rs:7639 against identity2/document-tested.rs:7694. The concrete private helper has two actual callers, legacy and identity-returning readers. Its internal Boolean chooses metadata minting only and is not a feature flag or an authority selector.

A fresh installation Arc is returned jointly with the actual parsed model and stored under the existing read_facts mutex. Retaining that Arc prevents installation-address reuse while an old token survives. The operation Weak separately prevents identity-allocation reuse while held. Equal XML, model equality, name, source size or address alone is not consulted. The Source has no Clone implementation. The exercised clone is an Arc handle sharing its same facts mutex. See identity2/document-tested.rs:5755, :7732 and :14940.

This token identifies facts installation, not a model revision. Its checker cannot certify that a caller has not mutated, replaced or paired a different CT_Document after the joint return. Actual Native consumers must retain the exact returned model once in their concrete sharing flow and separately prove current model/package/Source facts. No hinted/reused model may acquire an identity by a later getter. This is an explicit pending boundary in .claude/plans/F-X362-design.md:198 and :206, not a new implicit token power.

The checker first calls check_source, compares operation identity and reads the installed token under the same facts mutex. It neither mints nor replaces state. Safe successful family reads require mutable access to the same operation, so they cannot run concurrently with a live shared operation borrow performing this query. After the query returns, its true Boolean is an observation, not a lock or future-validity capability. A subsequent read can invalidate it. No thread-local history, global generation, mutable registry handle or callback is captured. See identity2/document-tested.rs:7672.

The new type consists only of Weak<()> and Arc<()>. Its automatic Send, Sync, Unpin, UnwindSafe and RefUnwindSafe follow from those concrete fields, without introducing model/registry auto-trait requirements. Adding Option<Arc<()>> inside the existing mutex-protected ReturnedWordRead does not introduce a non-Send/Sync field or change public Source/operation layout guarantees. These are static composition conclusions, not a newly executed compiler witness or thread test. The type has ordinary Rust layout, no repr or stable16byte ABI promise. Existing owner types' complete current auto-trait acceptance still belongs to the current-source port and final compatibility gate.

## Lifecycle, failure order and resource boundary

Successful new document reads replace the prior installation. Legacy document reads install no document identity and retire an earlier one. Paragraph and notes replacements explicitly use None, while comments installs a fresh Default record. Failed Result paths before the old successful installation point preserve the actual old facts and their identity, while retaining all original parser/registry/publication side effects. This is not global atomicity or unchanged-role certification. See identity2/document-tested.rs:7172, :7739, :7783 and :7833 and .claude/plans/F-X362-design.md:202.

No earlier fallible parser, admission, source-map or publication step is reordered by metadata minting. Existing poison expect panics remain outside the ordinary Result contract. The internal expect in the new public reader is tied to its fixed true mint selector, not to caller-controlled optional state. Ordinary Arc allocation failure is not converted into a new OxmlError or claimed atomic recoverable failure. This review does not certify allocation-failure behavior or every internal legacy side effect. See identity2/document-tested.rs:7665 and :7699.

The checker deliberately does not validate or clear either sticky ledger. It enrolls no input, creates no Original/current/Field role, grants no work and restores no earlier read maps. A current identity can coexist with a resource refusal. Successful source membership is not copy permission. This preserves docs/hld/04-opc-and-packaging.md:21 and .claude/plans/F-X362-design.md:200.

One successful new reader creates one new Arc<()> installation allocation, then shares it between the facts record and returned token. Cloning shares that allocation and increments the operation Weak bookkeeping, without another installation allocation. Legacy calls do not create this identity allocation. A token owns no model, Source or registry values, but its Weak keeps the operation identity control block allocated after strong operation identity ownership ends. Held tokens therefore retain real ordinary metadata, not zero memory. Repeated retained tokens are caller-owned allocations, not an internal history cache. The observed16byte handle, strong-count assertions and drop checks do not measure allocator headers, private record padding, whole parser allocation, RSS or timing. See identity2/document-tested.rs:7732 and :15135 and /private/tmp/s961-f362-read-identity2/HANDOVER.md:67. No Source ledger pays or waives these allocations.

## Actual evidence examined and limits

Identity1 compiler101 is the preserved Box-reference fixture setup error, with no semantic credit. Identity2 corrects only Some(p) to Some(p.as_ref()). Its recorded lower compiler0, zero diagnostics, pinned1.97.1/locked/offline/jobs2/stack8388608/DEV+TESTopt1 and exact5014source guards identify artifact eaea122384f47fea35c3c719c8ba3a32f7755e9f4dfcb20ed7640adde8f1e6fd. Membership, full interleaved logs and actual waited receipts substantiate six new test PASS plus four old controls, without replay in this review.

Inspected the actual assertions at identity2/document-tested.rs:14885 through :15361. They cover original/new complete serialized model and old paid output bytes, observed input/publication/family facts, repeated/new/legacy invalidation, actual family roots, wrong-root errors, foreign Source priority, missing installation and retained token lifetime. Parity does not prove every registry, role, receipt or counter effect. Family-root tests do not manufacture an impossible successful document identity on a paragraph/comments root. Missing cross-family premises are not silently counted.

The substantive QCTX test at identity2/document-tested.rs:15203 still executes both old paid producers in every cohort and compares equal590byte output. Nine consumers succeed. The normalized notes-replacement cohort refuses selected text work and makes Text sticky while Word remains nonsticky, with stale identity. A legacy document reread also stales identity while its consumer succeeds. Both cases appear in identity-new.log:11. This discriminates installation freshness without treating it as sufficient eligibility or a generic refusal theorem.

Generated-feasibility2 remains bounded counterevidence, not reusable-reader acceptance. Its observed146attempts include50complete pipelines,6first-copy refusals and90later sticky stops. All56reached preparations compare equal, so changed-result installs remain zero. Paid-fresh and retained routes stop at different stages, and physical identity remains current through actual resource refusal. Its compiler also retains the new unused-import warning and the old physical-reader assertion failure. See /private/tmp/s961-f362-generated-feasibility2/HANDOVER.md:49 and .claude/plans/F-X362-design.md:222. No fixed physical-reader, first-ingress, factory-skip or complete side-effect equivalence claim is accepted.

## Disposition

The exact Clone-only token and two concrete methods are a coherent additive metadata API direction within this bounded contract. No finding blocks that direction. INT may adopt this limited independent conclusion, with actual current-source port, concrete Native pairing and resource/compatibility validation still required.

This is not full F362 design approval, implementation completion, sufficient reader eligibility, a new read bundle, a factory skip, a Native carrier review or a genuine LOCAL gate. A1-A12/B1-B4, current F343/F363 composition, original/physical/first-ingress/context/owner/model/callback/namespace/schema/atomicity/Source/work checks, nine meaningful mutations, independent current implementation review, HLD/strict scope and final Native/Python/CLI/WASM/Word/hash49/CI/three-host SemVer/F286/RSS/timing/risk/fullverify/review/delivery remain due. The49baseline was neither run nor changed. Return control to INT without remediation or another phase.
