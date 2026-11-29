# F-X380 initial test source and matrix review, pass 1

**Verdict: 1 defect, 0 smells, 0 nitpicks.** The archive function has a missing sha2 import. Q1370 remains an explicitly unresolved LOCAL coverage obligation, not a newly qualified Source case. No compilation, public admission or semantic result was earned here.

## Scope and identity

Read HANDOVER.md first, then all37 manifest payloads, complete1633-line insertion/full candidate, literal case ledger, input/oracle contract, Source callability, commands, progress and current approved plan. Manifestbb17701668b14a206097e9c5076e81c3c2235b4645b39dd932b766bff5bb26fd authenticates every member. Actual worker is work/f-x380-codex at Base/HEAD278c32c5a80a9ab564802813feeea9215d314379, with only document.rs changed. The current approved Q1370 plan is9be1d21bc7b2c469b6389e3eb1dd8985a12abc15995ace7ffff1e78d84d425dc, distinct from the preserved claim plan2d4d6450.

Candidate44f8155fe8d85f9dc4a1630572fd2903d2b7590f31ea987d88b1f0abfb1c0bd3 is5211135bytes. Removing its one87868-byte insertion recovers the entire beforeimage248ddccf02b9aab5ec66608a7fb994575f57e16603a16d94267910f4169a824f. Thus all shipping code and original F37832 test bodies/assertions remain exact. The insertion is inside the existing document::tests module before the named F378 aggregate. Actual7188 tracked,24 Native and30 configuration hashes match their frozen after/current maps. Only document.rs differs between tracked before/after maps. No target was inspected.

I did not author this test or its matrix. This is independent source/matrix preflight, not contract narrowing, implementation review or execution approval. Only this report was written.

## Defects

### D1, the fixture archive function cannot resolve Sha256 or its digest trait

`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x380-codex/crates/rdocx/src/document.rs:65420`

The new nested archive function calls Sha256::digest(bytes), also visible at ADDED.indented.rs:315. The new test imports only std::cell::Cell. Neither its enclosing tests module nor the parent document module imports Sha256 or sha2::Digest. The file's existing sha2 imports are function-local, for example derive_font_key at:332, fx363_registered_a1_fixture_keeps_exact_physical_source_context at:68479 and fx320_sha at:69592. They are not in the new archive function's lexical scope, and use super::* at:89666 does not export another function's local imports.

This prevents the requested library test build from resolving the hash expression. Both the concrete hash type and its Digest trait must be available at the real new call, using an appropriate local import or equivalent fully qualified expression. Preserve the existing byte-to-hex conversion, input bytes and expectations. This is a static setup defect, not an observed compiler result or product RED. A future failed build must leave catalogue/body unvisited, as the proposed request already requires.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Case/oracle and harness assessment

No additional source defect established. Read every24 row and its subcase paths. The aggregate has24 unique literal labels, fresh row-local catch/stage/subcase state, actual public Result/cause recording and final failure aggregation. Catching one row does not credit its unvisited tails. Pending F378 observation TLS is cleared between independent rows. The final visited count means outer closures entered, not24admissions, public calls or successful subcases. FAILED_UNCLASSIFIED and actual stage/cause records require Root classification, with no101-to-RED conversion.

The fixture factory uses existing ordinary Document/OPC admission. The observation TLS, FragmentImportObservation fields, StoryKind variants, direct-body location, conflict policies, numbering helper, existing template helper and public rich/template methods are concretely accessible from this module. Qualified XML observations use the existing independent NsReader test decoder, including numeric entity values, rather than derive expected names/maps from final output. Compilation and input admission remain prospective despite this source inspection.

G-H/G-F distinguish selected header/footer-only p/r/table styles and numbering from excluded final/unselected dependencies. Effective formatting, overrides, opaque atoms, part-owned same-spelled relationships and save/reopen are checked. C-CONFLICT freezes the old A/AMerge1 prefix and distinct S name, classical comment-map/variable-width edits and REF/body bookmark transport. C-CHAIN/C-NONCASCADE use literal occupied maxima, P41->11/7->21, S40->12/6->22/8->23 and shared P abstract11, with fixed-point style/list links and independent malformed/duplicate/unresolved predecessor observations. Their separate existing noncascade regression remains due.

U-MAP requires actual initial leaf reuse before testing the new semantic suffix. Literal fresh H/K names, two H aliases, main REF/anchor transport, secondary K reference closure, old owner bytes and old main users are independent assertions after save/reopen. U-SAME retains unchanged reuse. This is ordinary General graph coverage, not Source publication authority. Rich record/section/region and public template zero/one/many/grammar/formatter branches have separate counts and graphs. External direct/descendant cases use the same fragment bytes for rich refusal and General admission. Old-first isolated/combined guards and late allocation have actual setup premises and atomic model/package/identifier/style/numbering/notes checks. Earlier setup/refusal frontiers must stay separate from suffix failures.

Generated inputs are not yet actual ZIP artifacts. Under a later grant, F380_FIXTURE_DIR must name the new durable directory before this body so archive writes bind exact Native inputs to the required installed SAME-INPUT Python LOCAL. Its optional ordinary-test environment behavior supplies no installed-input credit. No Python install/import, package parity or final gate was performed.

## Q1370 source domain and readiness limit

SOURCE-CALLABILITY.md:13 correctly identifies all three existing import_document_fragment_content callers. In the frozen worker, document.rs:56453 is the only Some tuple. from_part_source at:1535 prepares/clones the same current document before projection, then template_import_repeated_blocks passes that input directly onward after drawing occupancy handling. The other two callers use None. The structural loop has no callback between factory and import. TemplateEvaluation's private data/formatter state prevents arbitrary construction in this document test. Existing formatter operands do not provide a destination document/style-definition mutation handle. Actual related-source lookup retains registered storage or the frozen original-part Arc association. Equal bytes create no Source authority.

The S rows therefore represent genuine Some/Bytes selection, identity7->7/40->40 keys, owning-source presence/absence, healthy no-old-changed-header publication and save/reopen. Their private numbering controls exercise the actual missing-part/changed-abstract/changed-instance identity checks. They do not prove changed-S source byte publication, fresh H/K/REF transport through Some, actual new suffix Source work or no-extra-publication counts for that changed route. The unchanged public template rows likewise do not manufacture a distinct source/destination definition conflict. General U-MAP cannot substitute for those Source-specific conjuncts.

This is the existing Q1370 A6/Q1364 LOCAL gap explicitly retained by SOURCE-CALLABILITY.md:21 and REQUEST.md:11. It is not resolved by source-callability inspection, a private arbitrary receiver mutation or24labels. The current evidence establishes the admitted same-current-document route, not global unreachability of every syntactically possible Some tuple or a theorem that all future supported definitions compare identically. Root must explicitly dispose the qualified baseline scope and either obtain a genuine supported operand or independently reconcile the matrix contract. No such narrowing or waiver is approved by this report. The ordinary independent rows remain distinguishable from that unresolved qualification.

## Pending gates

Defects:1. Smells:0. Nitpicks:0. D1 needs normal remediation and affected preflight before any build grant. Q1370 needs the separate explicit Root disposition above. No compile failure, unadmitted fixture or arbitrary Err may count as semantic RED.

The proposed one-build/sole-positive-catalogue/sole-body sequence binds actual manifest/lib/test/compiler features/build-finished and copied executable before invocation. All actual24stage/subcase outcomes, FIXED tails, original integration controls, genuine Source/resource observations, contradiction negatives after real handoff, meaningful sensitivities/restoration, scoped checks, HLD, full independent microscope and integrated provider checkpoint remain due. Installed SAME-INPUT Python is still mandatory LOCAL before F374. Word/schema/render/hash49/seven samples, installed APIs/typing, Source/resource/F286, CI/SemVer/WASM and final acceptance remain pending. END.
