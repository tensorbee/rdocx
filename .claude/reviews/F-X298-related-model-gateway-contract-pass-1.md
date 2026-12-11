# F-X298 related/model gateway source-contract review, pass 1

Verdict: 0 defects, 0 smells, 0 nits in the bounded proposed gateway contract. This is an independent source-only review, not whole F298 design approval or implementation proof. Scope authored the reviewed packet. The reviewer did not author it.

## Custody and reviewed scope

Reviewed the complete REPORT.md, FIELDS.json, lexical occurrence and callable navigation inventories, HANDOFF.md, predecessor authentication and SOURCE_PINS.json under /private/tmp/s961-f298-related-model-gateway-closure-1. All seven manifest members and all 56 pinned current files authenticated by SHA-256 and byte length. Manifest SHA-256 is 5d69f3a166e2033e4c02eaeb1d06aa62a94927722e98dac9b54e52096d03d9a3. REPORT.md SHA-256 is 87ac2c2062a198937e0ee596e6ce856ff2ec8ae64214f582591aa4db2e6fa45c.

The declaration comparison matched all 59 current Document fields and all 31 DocumentIdentifiers fields by name and type, including the optional scanned_parts field. The packet labels its 1323 lexical matches and 514 nearest-function labels as navigation, not a semantic control-flow proof. That limitation is appropriate. Sources: crates/rdocx/src/document.rs:5612, :8018 and packet REPORT.md:27-31, :137-149.

Prior vector and occurrence reviews retain only their original source-contract scopes. This pass does not repeat or extend their verdicts. It reviews the proposed whole-root, nine related-model and identifier-owner gateways and their composition requirements.

## Findings

Defects: 0.

Smells: 0.

Nits: 0.

## Source conclusions

1. The proposed DocumentModel gateway preserves the real separate opening token. DerefMut clears opening_clone before make_mut and before exposing the mutable CT_Document. Reached no-op mutable access still invalidates that token. unproved and opening_pair remain actual constructors, and into_inner remains an owned return with a real payload-clone fallback. Explicit payload PartialEq and Debug do not turn allocation identity into Source permission. Sources: packet REPORT.md:33-47 and crates/rdocx/src/document.rs:7945-8010. Current CT_Document and CT_Body derive PartialEq and carry substantive body payloads at crates/rdocx-oxml/src/document.rs:13107, :13723. Existing Field equality still performs its actual cached-result reads at crates/rdocx-oxml/src/text.rs:8584. No new Eq implementation or pointer-only authority is proposed.

2. The related-owner rules distinguish restoration handles from independent mutable working copies. flush_numbering_emission may save an Arc handle, but current numbering and identifier mutations must detach the live candidate. Actual note/comment namespace closure copies remain deep owned payload copies. Canonical numbering reserves its fallible IDs before its mutations, while the subsequent publication closure restores numbering, both ID sets and paragraph references on either Result outcome. Sources: packet REPORT.md:49-79 and crates/rdocx/src/document.rs:25434, :29480, :29909, :29957. This is a concrete restoration contract, not permission to mutate a saved shared handle.

3. Actual source replacements, staging, reopen and field publishers keep their existing readers, delayed installation and error ordering. The proposal retains clone_for_staging cache resets and all dirty/owned/signature/name state. Reopen performs real reads, repeated-ID checks and reconciliation before restoring live numbering. Owned settings/web carry remains conditional on the current owned flags. Sources: packet REPORT.md:60-79, :125, :147-155 and crates/rdocx/src/document.rs:16989, :25205, :28047, :28178, :28353, :28554, :28620. Sibling field publication remains staged and source checked at crates/rdocx/src/field.rs:3995. Local identifier transactions in comments and bibliography must detach their local handle and publish only at the old success boundary, as specified by packet REPORT.md:147.

4. The note inventory reflects the actual asymmetry. Footnotes have a retained typed model. Endnotes are located through the package relationship and reparsed from the selected actual part into a local model. No retained endnotes field or symmetric cache is invented. Existing missing/duplicate relation, normal-record and ambiguous-ID behavior remains. Sources: packet REPORT.md:85-93 and crates/rdocx/src/document.rs:39089, :39118. Related dirty flush keeps additive-footnote refusal, namespace handling, source handback and original relation-install ordering at crates/rdocx/src/document.rs:29779.

5. Settings, web settings, fonts and theme retain concrete candidate helpers and their existing absence, default, raw/source and serialization behavior. The optional Arc rules preserve lazy construction and the old presence check. Public removals, BuildingBlock/numbering/font snapshots and other owned model returns remain owned payloads. Mutable borrows remain tied to the actual owner, rather than a temporary Arc or shadow model. Sources: packet REPORT.md:107-135 and crates/rdocx/src/document.rs:46547, :46558, :47187, :47921, :47999, :48026.

## Unperformed obligations and approval boundary

The source contract is finite enough for adoption in its stated scope. No Rust migration, all-target compilation, parser or writer execution, actual COW detach/clone count, held-handle or failure-atomicity experiment, allocator accounting, native/oracle run or numerical qualification occurred in this pass. The carrier obligations in packet REPORT.md:159-171 remain future proof, including real no-op mutable invalidation, unique/shared owned extraction, complete mandatory identifier comparison, actual endnote errors, source/refusal ordering and held snapshots.

The inventory-splice child, occurrence/version integration, F300 owner survival/backing charge, F295 work observation, F286 mandatory memory/mode contract and existing LocalCell302-byte/BindingPieces28-ID failures remain open exactly as packet REPORT.md:173-179 states. Full Source, Field, resource, fallback, schema, package, typing, WASM, hash and integrated numerical gates remain required. No provider completion, new ownership inference, public return migration, budget increase or fine-grained related-AST sharing is approved here.

Only this private review file was written. No product or canonical file was modified and no product/compiler/runtime action was executed.
