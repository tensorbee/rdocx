# F355 Field clone frontier, contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: accept the new note as factual canonical-source inventory only. Its ownership distinctions, containing routes and concrete placement stops are supported by source. It does not supply an implemented preflight, complete allocation/capacity proof, error-preservation proof or shared funding. B1/B2 remain hard. No public API, source policy or implementation is approved.

## Authentication and scope

Reviewed only the markdown_field_fix-authored FIELD-CLONE-FRONTIER-SITES note, SHA-256 `7e59b42198d8d173948e6171accd61922b463790907390c08aaea6e76df17bbb`. Independently authenticated every listed canonical product, plan, progress and supporting-document pin. Native remains6ba15d67, lower text77b779b1 and document3863ab1f. No mutable F358 private source was inspected. Evidence: `.claude/scratch/F-X355-current-design-20261120/FIELD-CLONE-FRONTIER-SITES.md:71` through line85. The reviewer's earlier replay/preallocation investigation is excluded from independent reapproval.

Native's new-block path really emits XML first, including the scoped actual repeat_source/finish_source transport, then stages Arc::new(BodyContent::clone(item)). Reused blocks share their existing Arc and skip that clone. The input remains the actual immutable item, not emitted XML or a comparison reconstruction. Evidence: `crates/rdocx/src/document.rs:11706`, `:11718`, `:11736`, `:11751` and `:11759`.

## Actual Field ownership and traversal

Ordinary Field Clone calls clone_fields(None,None). No frozen-child vector or conditional template_mint_field operation is selected. The separate prepare_template_in path supplies work and may normalize, so it cannot stand in as ordinary Clone's accounting. Evidence: `crates/rdocx-oxml/src/text.rs:2120`, `:2142`, `:2176` and `:2188`.

The note correctly inventories the actual owned child order: instruction and switch nested arguments, cached_fields, then direct Field content in every present simple/typed/parsed cache. clone_with_children copies all present alternatives regardless of current display authority. It independently copies instruction text, switches, cache strings, legacy metadata, nested-order/comment vectors and cached run properties/raw/alternate drawings. Child Fields are moved from the completed sequence into their actual parent slots rather than recloned at consumption. Evidence: `crates/rdocx-oxml/src/text.rs:2227`, `:2261`, `:2285`, `:2299`, `:2311`, `:2340` and `:2350`. Legacy owned strings versus scalar choices match their concrete types at `:6245`, `:6253`, `:6265` and `:6350`.

FieldSource and FieldRunSpan share their Arc payloads. The optional receipt clones its existing Weak handle without minting. OrderedFieldResult shares paragraph/normalized XML Arcs while copying normalized_cache. Stored source instructions, raw XML and baseline cache alternatives are therefore not new deep payload copies merely because reachable. Evidence: `crates/rdocx-oxml/src/text.rs:2331`, `:2369`, `:6226` and `:9084`.

The resource-owner walk genuinely has a broader, different purpose: it includes ordered paragraphs, original instructions, original caches and spans. Reusing it as a clone-byte walk would misclassify shared state and omit the clone algorithm's temporary buffers. Evidence: `crates/rdocx-oxml/src/text.rs:7612` through line7673.

The temporary frontier inventory is accurate. Each Enter obtains an allocated child-reference vector, schedules a Finish and child entries, and each Finish split_off creates a separate child array. pending/completed buffers coexist with constructed payloads. Total pushes and total requested storage differ from peak simultaneous slots/payload. Counts alone do not prove Vec growth, allocator capacity or a safe preallocation check. Evidence: `crates/rdocx-oxml/src/text.rs:2134` through line2181 and the reviewed note at line35.

## Containing routes and placement limits

BodyContent, CT_P and CT_R clones copy stored fields, including properties, metadata, controls, revisions and alternate drawings. Debug implementations and release derives support the same ownership routes. Canonical Ruby owns annotation runs/raw buffers and paragraph base ranges, with no natural Ruby RunContent variant. Evidence: `crates/rdocx-oxml/src/document.rs:10165`, `crates/rdocx-oxml/src/text.rs:9711`, `:9729`, `:17301`, `:17327`, `:9130` and `crates/rdocx-oxml/src/ruby.rs:386`.

The additional private routes are concrete. CT_Sdt's derived Clone includes raw slots, attributes, pending byte pairs and InlineRunSource.original CT_R, beyond public current content. Revision clones recurse into owned runs/prior properties and nested revisions while sharing content_paragraph/read_context Arcs. Run/paragraph properties can retain these revisions. Both CT_Shape.text and text_body are owned Clone alternatives, including through alternate drawings, irrespective of which is authoritative for publication. Evidence: `crates/rdocx-oxml/src/content_control.rs:1217`, `:1305`, `:1318`, `crates/rdocx-oxml/src/revision.rs:329`, `:341`, `crates/rdocx-oxml/src/run_properties.rs:560`, `crates/rdocx-oxml/src/paragraph_properties.rs:435` and `crates/rdocx-oxml/src/drawing.rs:484`, `:2145`. These facts justify rejecting a visible-runs-only clone inspection. They do not certify all unrelated leaf-byte formulas complete.

The proposed lower-private session inspection is expressly conditional. Field-private slots and CT_Sdt retained originals require actual internal cooperation. owned_clone_children itself allocates, so calling it and measuring afterward cannot prebound its allocation. Existing infallible Clone cannot silently become a new fallible refusal, and moving a check before emission may change old first errors. An after-final-emission check must still inspect the same immutable item before Native actually clones it, including empty-additions paths. The note preserves these stops rather than claiming an existing callable seam. Evidence: reviewed note line53 through line69 and `crates/rdocx-oxml/src/text.rs:2120`, `:2227`.

The current operation's real Field emission and Source/copy reserves remain separate from clone-storage arithmetic. Ordinary clone_fields(None,None) carries no work debit. An inventory cannot prove two-pass funding, add input credit or establish a universal clone quota. This matches the sole draft's explicit B1/B2 and Q378 boundaries at `.claude/plans/F-X355-design.md:130`, `:132` and `:157`.

No findings are manufactured for the acknowledged missing capacity, complete leaf traversal, preallocation/error-order and unchanged-funding proof. Only this fresh report was written. No source, compiler, tests or runtime claims were added. Review ends here.
