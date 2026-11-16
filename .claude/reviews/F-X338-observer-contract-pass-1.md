# F-X338, bounded B11 observer contract, pass 1

**Reviewer**: Codex contract_334. I did not author the F338 prototype, original37 test, causal probe, accepted-text policy or this one-call proposal. Prior F331 implementation and later preservation of these immutable F338 packets are disclosed. This pass audits the observer proposal, not my earlier F331 implementation or any complete F338 product contract.

**Reviewed**: Only replacing `Some(p.text())` with `Some(p.accepted_text())` in the successful saved-main direct-body observer of the private original37 helper. The optional additional regression-group paragraph in the proposal is excluded. Canonical HEAD was clean `3dd9c059d40dee90a07515a9e38447b7842ec456`. No Source or runtime execution was authorized or performed.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in this bounded proposal. The one-call correction matches the intended public visible paragraph text contract. Actual correction, unchanged35 proof and full37 success remain unexecuted requirements, not results of this review.

## Defects

0 defects found.

## Smells

0 smells found.

## Nitpicks

0 nitpicks found.

## Authenticated inputs

Read the story custody HANDOVER first, canonical repository/workflow/review instructions and the exact proposal. Proposal SHA256 is `42c6c169a94c69399d01fc4904e2492f57b53e9ce0123dfc11fa8f31fd2a81a5`, PINS `d899752e8379bb494080a3cb9201579f35948372909ce8d1bab5b5e42831ba2f`, manifest `5d8f94f06c57d56dfb60a91cd38cf20989f39c2115b9f1299afceecd8a4f4dc9`. Both listed members authenticate. PINS retains its historical canonical integration head f562112f, distinct from this audit's later canonical metadata head3dd9c059.

Every member of the causal64 packet authenticates against manifest `1c936964ab8d9571912a15f74ba4678edc81cc6f3b1379ef10226d3206975de2`. Every member of the fixed802 packet authenticates against `3152349349ded3436b01fde69395bff451a7892c02c35644a5a4ffc686d74daa`. Private frozen Native is `64e4f0873ec9dee291fdd8bfe182b1927b746a67fb7101fa4c5fb30bab29e0ed`, template `0ab491f6cd425076f22dc93272c5c6711d720f417da781580e3ef5258720e0ef`, integration test `d68a42f308a0d0fe9523b196a3c39ac1851130596040fd06ec061ec5c535dada`. The relevant private lower text `77b779b18603be968129a57f3a2323505a147ac854ee03e5beeb1c2b28c5a20f` and Native paragraph `0346648860ff22a0f37f6ab830ead67379ac903069a2e4d46af2fa73ea9c4b7a` are byte-identical to their current canonical counterparts. The private Native/template/test as wholes are not claimed canonical.

## Method and domain conformance

The actual proposed site is `/private/tmp/s961-f338-current-prefix-proto1/tree/crates/rdocx/tests/integration_test.rs:53558`, within the unchanged saved `/word/document.xml` parse. Direct `BodyContent::Paragraph` selection, physical iteration order, empty-string filtering, joining with `|` and the enclosing body array/JSON fields remain exact. It does not switch to Native's potentially broader document paragraph traversal, descend into tables or controls at the body level, or alter the independent boxes, marks, drawing IDs, calls, count, reopen and refusal observations.

At `crates/rdocx-oxml/src/text.rs:18383`, CT_P.text collects run.text. At :9991 the run uses Field.effective_projected_text, whose visibility gate at :8420 includes complex fields and excludes the simple form. Thus an empty direct lower projection alone does not prove loss of a simple-field cache.

At text.rs:18439, accepted_text uses the existing accepted-view projection. Its actual simple-field branch at :17788 reads effective display or the retained simple-field source. Public immutable `ParagraphRef::text` at `crates/rdocx/src/paragraph.rs:2778` and mutable `Paragraph::text` at :900 call that same accepted_text method. This supplies the concrete existing callable promised by the proposal. No cache evaluation/update, parser modification, Field policy change or new getter is needed.

These methods are not universally interchangeable. The accepted projection at text.rs:17761 traverses accepted boundary owners, including revisions and qualifying preserved wrappers, whereas collect_runs at :23057 follows the older direct/content-control run collection. Therefore static getter equivalence outside the B11 fixtures would be false. The proposal already requires actual unchanged35 output identity and stops on any other difference. That is necessary coverage, not an omitted requirement or permission to repin another row.

## Causal and fixture evidence

The exact B11 constructors at private integration_test.rs:53801 contain one bookmark range named TB inside each actual VML/DrawingML text box and one direct body fldSimple REF TB with cached text ref. The expected objects retain body ref, marks TB/MailMerge1 and their original other fields. Causal `probe.rs:96` uses those literals and qualified original constructor bodies, with literal and genuine complex-field controls. Constructor extracts are preserved in the authenticated packet.

The actual causal compiler and runtime both exit0 with bounded waited receipts. Executed standalone artifact is `b9fb741727337c23d405c0b88b5076fec1ec92ec934b1dac6cc2dc801662920d`, linked from the identified normal producer libraries, not a cfg(test) Native executable. The unused-import warning is retained and is not a strict-pass claim. I consumed these records without executing them.

All six actual cases were inspected. Both simple cases have lower direct paragraph texts empty/empty on original input and saved output, while original, live post-render and saved-reopened Native paragraph texts are empty/ref. Actual Simple form, instruction and cache ref remain present. Both literal and both genuine complex controls give empty/ref through both text paths. Separate input, before-save and post-render package/XML observations prevent an after-only inference. The render instance is separate and unprimed. No getter or save on the separate before-observer instance is credited as a preparation step on the render instance.

Actual namespace-qualified saved marker intervals retain TB=one and MailMerge1=two, with the two nonoverlapping physical ranges for each carrier. Actual REF TB evaluation resolves one while retaining stored cache ref in the simple/complex controls. Those facts remain independent of the body getter, rather than treating paragraph text as bookmark membership or target resolution. This supports the narrow observer mismatch and refutes a claimed disappearance of the cache at these particular observed boundaries. It does not establish every broader copied-field invariant.

The fixed original37 log contains37 unique rows and true full-original-location checks. Exactly the two B11 rows differ, solely expected body[ref] versus observed body[empty]. Every other actual/expected object matches. These are the historical old-observer results, not proof of the proposed call's runtime output. No expectation, fixture, location, mark, cache or instruction has been corrected in this audit.

## Required later proof and limits

A separately authorized implementation must preserve all37 expected objects and show full37 equality. All35 non-B11 actual JSON outputs must be byte-identical to fixed-product1. The two B11 output differences must be confined to body empty-to-ref, with their remaining fields exact. This guard covers the additional accepted-wrapper/revision semantics and potential changes to empty filtering/joining. Any further delta requires return to INT, without filter, normalization, expected-value edit or cache mutation. Current packet identities and all old failures must remain preserved.

The optional extra regression-group proposal was not reviewed as a concrete authorized test specification. X2 necessity/restoration, E9/E9b intended deltas, inherited callback mismatches/F372 reconciliation, full F338 design and approval, actual current-prefix composition, Source eligibility, F362, all A1-A8, meaningful mutations/strict checks/HLD and final integrated gates remain pending. The wrong-freshness restored X2 artifacts are not restored-source evidence and are not used to close this observer proposal.

Only this report was written. No Source, helper, test, expected value, plan, progress, evidence packet, seal, target, process, status or commit changed. This review ends and canonical report ownership returns to INT.
