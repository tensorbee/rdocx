# F355 matched fragment input contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Review only q511/Root's proposed matched scoped fragment input at .claude/plans/F-X355-design.md:821 through :883. I did not author this pair/enum proposal. Earlier staging analysis, source authoring and other finite assessments are disclosed context, not recertified here. Read current sole plan/progress and ordinary canonical producer/importer/opening source. No source readiness, full Source association or typed metadata outcome implementation is inferred.

## Producer and matched ownership

The existing producer already returns the two owned components together. DocumentFragment::from_part_source validates selected content, prepares the actual template package and invokes project_fragment_part_source at crates/rdocx/src/document.rs:1535. That projection composes the whole main Source, repeats/finishes it and installs its produced bytes into the candidate main part at :34353. The producer then writes the archive and returns DocumentFragment plus TemplateFragmentSources at :1576 through :1587. A private pair can retain this actual construction relation without copying XML or constructing another Source.

The actual repeat caller receives the tuple at crates/rdocx/src/document.rs:54091 and passes the archive bytes with the companion sources to the scoped importer at :54121. Moving those jointly produced values as TemplateFragmentInput preserves an existing ownership relation that the current separate operands can obscure. Its struct type alone proves no relation, as the proposal explicitly states at .claude/plans/F-X355-design.md:845. Construction must remain at that real producer and the pair must remain whole through the matched call.

## Consumer and policy closure

The two enum forms have concrete different consumers. Ordinary DocumentFragment::import_content_staged supplies archive bytes and final-section policy without template context at crates/rdocx/src/document.rs:1598. Rich fragment import calls the substantive importer with final-section false and external relationships false at crates/rdocx/src/field.rs:5595. The ordinary document-fragment wrapper uses external relationships true at :5615, including the ordinary repeat branch at crates/rdocx/src/document.rs:54152. The scoped repeat branch also currently reaches that true policy at :54121. The selected enum can retain these actual combinations without a parallel template/context argument.

The proposed two seven-input functions retain policy, destination part, numbering ownership, note-copy handback and identity state. They replace the current related byte/final-section/template operands at crates/rdocx/src/field.rs:5615 and :5843. No real caller is removed by the finite inventory. Plain must not acquire matched Source authority merely because its bytes equal a retained Source. Scoped retains the producer's actual final-section and external-relationship policy rather than exposing arbitrary new combinations. These obligations are explicit at .claude/plans/F-X355-design.md:879 and :881.

## Opening, borrows and error boundaries

The current scoped branch reads its supplied archive once, then calls Native from_opened_package with operation, main Source and related borrows at crates/rdocx/src/field.rs:5859. TemplateFragmentInput::open can own that substantive recipe: borrow its archive and source fields together, perform the existing reader/open work, return the owned Document and existing final-section flag, then end its borrows. The importer can subsequently move the sources into its later handback, currently constructed at :5874. No returned Document lifetime borrows the pair in the existing API. Exact new Rust borrowing remains uncompiled.

Adding Option<&TemplateFragmentInput> to ScopedDocumentRead can use the same source-borrow lifetime as its actual source and related fields at crates/rdocx/src/document.rs:1389. This does not require a self-referential owned pair. Actual matched construction and complete source moves remain essential. Existing direct-source callers without a matched archive can pass None and gain no archive association.

The old error wrapping has a precise boundary worth retaining. The scoped OpcPackage::from_reader call uses ? at crates/rdocx/src/field.rs:5860, before the trailing invalid-document-fragment map_err applied to the Native opening Result at :5873. A substantive pair.open can preserve this by leaving its package-reader error direct and applying the old wrapper only to the subsequent Native-open Result. Applying one new outer wrapper indiscriminately to both steps would not preserve the selected contract. This is a concrete feasible implementation obligation under .claude/plans/F-X355-design.md:883, not an observed error in an implementation of the proposal.

New observation/group/producer metadata must retain the separately selected typed creation boundaries through the larger importer. The existing fragment-error string wrapper is not a classifier for those outcomes. The proposal honestly leaves that exact private outcome plumbing unimplemented at .claude/plans/F-X355-design.md:883. This pair does not itself supply or certify that channel.

## Actual input association and limits

Ordinary opening obtains doc_xml from the actual opened package lookup at crates/rdocx/src/document.rs:30065. The package exposes its retained shared part Arc through crates/oxml-opc/src/package.rs:1181, and Parsed::of clones the package at crates/rdocx/src/document.rs:8583. That ordinary shared-input route is distinct from scoped source_document parsing the separately owned Source at :30122.

The current scoped byte comparison at crates/rdocx/src/document.rs:30104 remains an integrity guard. The real whole-Source finish/install, archive writer/reader and matched open recipe provide the proposed Source-to-new-package association. Existing later TemplateMainSources::from_fragment_read already pairs the actual opened package part with the supplied main Source at :11109. No equality check alone establishes that association, and no part of this pair proposal translates it to an older frozen OPC Original input.

The contract expressly leaves kept/hinted model reuse, older Original association, related domains, metadata storage/funding, source/type adaptation and full B1/B2/provider readiness open at .claude/plans/F-X355-design.md:883. Arc moves, pair/enum layout and the archive's existing real read/write work remain costs. No new identity token, Source factory, strong model snapshot or public API is needed for this bounded ownership direction.

## Disposition and activity

Zero defects, zero smells and zero nitpicks in the finite proposed matched-fragment mechanism. Actual construction, borrowing, old-error wrapping, typed new metadata carry and Source/input proof still require source qualification. This review supplies no source lease, compiler result, full SourceReady or formal advancement.

Read ordinary canonical Rust and current plan/progress. No source, shared record or progress note changed. Only this report was written. No private live tree, target, Cargo, runtime, saved helper/controller/script, process record, held tree or stopped alias task was accessed. End review pass.
