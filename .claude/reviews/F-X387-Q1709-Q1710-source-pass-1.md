# F-X387 Q1709 and Q1710 Source33 applied pass 1

Independent read-only applied review. No source, plan, scratch, progress, target or runtime was changed. This pass ends at this report.

## Bound material and scope

Authenticated all22 members of `.claude/scratch/F-X387-Q1709-Q1710-source33-20261130/MANIFEST.json`, SHA-256 `03c3035bbb7279685d21478d32e82d206f91b371762519e5bc2b7fe09373c42d`, and read the complete permanent diff, census, preservation, identity, inverse and handover material. Handover SHA-256 is `932a703e73d86ae2587ec613168054a2134ca2184e00f80639d36980ce638586`.

Current worker comparison and progress match the sealed images exactly: `2dce92c37655821ccfe7b779a3e95645d8748346fc061a9975adf17b951a301b` and `a6655b030fa27019587e7410bda5fd816e91d343616af8bcac0d6c6c1021d0f5`. Authenticated all7109 tracked inputs, source355 and configuration30. Only comparison changes in the tracked source map. Current operative plan is `cf8e933996688764cf03aec35d6c28ac5e6286265c33ded8a39ab85a49ef0b1e`, with historical worker679d preserved.

Independently replayed Source32's13 temporary inverse operations against the recorded beforeimage, recovering complete Source31 `3b65b746b2dd8805a3e35586f43734c37f6620ca00583b1963bdec6ba2ddd7db`. Independently replayed Source33's20 inverse operations, recovering that same complete Source31. Thus the reviewed delta is the permanent change after temporary observation removal, not a retained Q1705 diagnostic variant.

The scope is one source file, with one existing reader's physical-observation/cost/lifetime changes, the existing private capture helper and its caller migration, plus additions inside existing test functions. All287 names remain. The diff preserves the original four geometry cases, thirteen damaged-proof partners and all other281 function blocks. The105-field/TLS region and inherited Q1577 observations precede the first changed region and remain exact. No selector, module, file, public API or work field is added.

Source citations below name the frozen worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs`. Its line numbers equal the packet's immutable `AFTER-comparison.rs`.

## Findings

Defects: **1**.

Smells: **0**.

Nitpicks: **0**.

### D1. Required instruction-child positive assumes capture evidence its selected pipeline does not produce

`crates/rdocx/src/comparison.rs:43805`

The new discriminator asserts one actual instruction child and no cached children on the root at `:43795` and `:43796`, then expects the actual instruction child's occurrence and metadata at `:43805` and `:43809`. Those are honest assertions before qualification, but their required producer is absent from this selected capture route. The later successful-site expectation cannot currently qualify the intended physical-scope discriminator.

The helper starts an empty SourceSnapshots and captures the actual document body at `:43178`. Ordinary paragraph capture visits each actual RunContent::Field at `:20861`, creates that Field's occurrence at `:20933`, and constructs its metadata. Nested instruction Fields remain owned children of that root, rather than independent occurrences in the paragraph's run-content loop.

The root occurrence calls capture_result_descendants at `:19692`. That routine calls graph_owner, then immediately returns when the root's cached-child list is empty at `:20077`. This is exactly the fixture's asserted root geometry. The real instruction child is visited through graph_owner's instruction traversal at `:20046` and graph_tree at `:20052`, but those calls populate graph/model coverage, not field_occurrences or fields. The instruction_graphs path at `:20360` likewise copies only field_graphs and does not supply source occurrence or metadata. The result-binding path that inserts actual occurrences at `:20253` and actual metadata at `:20402` is not reached for this root.

Therefore, if the constructor/cardinality assertions hold and setup returns, the instruction-child occurrence assertion cannot succeed through this producer. If a constructor or setup premise fails earlier, that is also not a physical-node qualification result. No runtime has been observed here, so this finding does not name an actual panic or claim an executed first gate.

This is a source-proven test/capture-premise defect and incomplete discriminator closure. It is not evidence that the new O(1) node predicate itself fails, nor automatic authority to add instruction-child Source capture to production. Root must select a separately reviewed closure consistent with actual admitted evidence. Preserve the original fixture, explicit availability assertions and original geometry controls. Do not inject an occurrence/parser/record, erase the assertions, learn an expected zero from execution, or treat graph coverage as Source authority to make this positive pass.

## Applied production assessment

The original semantic active value remains unchanged. The physical-node branch at `crates/rdocx/src/comparison.rs:15641` preserves active first and evaluates the scalar fallback once only on its false side. The checked pending-check observation is in that same evaluated operand. No Field-stack or ancestor scan is introduced.

The local descriptor is initialized and counted once at `:15558`. Depth increments only after a successful actual nonempty physical-frame push at `:16466`, and only for its direct observed-control Option at `:16469`. Decrement uses that popped direct Option at `:16483`. Empty/unobserved frames do not contribute. Positive-sized allocated live frames bound increment, and each counted frame is popped at most once. Existing malformed-input matching and Result priority remain unchanged. No depth-zero acceptance predicate or new fallback is added.

The node push remains actual same-reader path, projected path, opening, QName/local, namespace flag and top Field selector at `:15656`. Actual descriptor capacity growth, both stored path capacities, local-name capacity and copied path lengths are measured after the real push at `:15666`. The old estimate is replaced, not retained as a duplicate charge. Checked multiplication/addition sets the existing invalid-work flag, and no allocation/Clone/producer is executed under the work RefCell borrow. Costs remain cumulative on failed prefixes and disposal does not refund them. No allowance or threshold changes.

Whole-vector disposal follows the sole product qualifier call at `:16635` and `:16638`. The three product node-read sites remain inside that consumer at `:15029`, `:15349` and `:15352`. Retained sites own their physical paths, domains, pieces and real source/physical Arcs. Existing control indices have no later product node consumer. Subsequent successful walks rebuild both vectors before consuming them. Derived GuardField clones consequently do not copy the disposed node buffers. The one extra direct qualifier call at `:43539` is the explicitly directed missing-observation test, not a hidden product caller.

The unchanged accepted-control, Field-phase, namespace, source/model/constructor, owner, payload, canonical-cell and direct/representation/cell conditions still confer permission. Added structural presence alone does not. No additional product correctness, panic, OOXML or structure finding was established in this affected delta.

## Caller and test assessment

The private capture helper's story operand is owned at construction, before body capture. All eight old expressions migrate: six retain the exact prior package-part label and role expression. Only the two healthy-policy publisher captures at `crates/rdocx/src/comparison.rs:43839` and `:43840` supply body. Two new directed calls use the old package-label context, making ten expressions total. No claim or captured origin is rewritten afterward.

Body15 checks actual frame/occurrence/origin story and role at `:43853`, and actual emitted ControlPayload owner/association at `:43884`. Its original package, healthy expectation and all later role/cell/conflict partners remain. This corrects the previously established setup mismatch in source, without claiming those formerly unvisited tails now pass.

The consumed-node test starts with genuine qualification, verifies disposal, clears only prior qualified sites, and retries against the actually absent observations at `:43534`. It preserves package/model custody and cannot supply invented proof. Existing foreign/missing owner, arena, physical-part, parser and constructor partners remain unchanged apart from the explicit helper argument.

The two no-control root-instruction inputs differ by an actual extra instruction Run. Work is reset after setup and before qualification, and the test compares actual selected-event observations rather than allocator totals or a learned quota at `:43738`. This discriminates an overbroad fields-nonempty scope while requiring complete display and no qualified control. The instruction-child positive remains blocked by D1 and supplies no coverage credit.

## Applicability and pending gates

The adopted contract review remains applicable to the actual O(1) scope, unit and lifetime choices. Prior Source29/30/31 applied assessments retain applicability to unchanged bridge, parser, owner, role, mapping and physical-proof code. This affected pass is not the full working review and does not close inherited cleanup or HLD debt.

Source33 is uncompiled and unrun. Standalone rustfmt/static receipts are not a Cargo or Native result. Source31's thirteen actual passing functions and Source32's two actual failures retain their historical source epochs. Actual copies, capacities and fallback observations are materially changed, so old resource results cannot qualify Source33. Original Mixed's diagnostic/staging coverage still does not establish absent acceptance, rejection or save/reopen behavior.

Q1705 is removed, but the inherited429 Q1577 reference lines,35 markers, eleven diagnostic fields among105 total fields and old opaque/QName activation remain. No cleanup was authorized or performed in this delta. Separate cleanup, HLD03/04/10/12/14, strict/FMT, full working, source-resource/scoped/LOCAL and independent lifecycle/final riders remain pending. No Native grant or product repair follows from this review.

END. Return control to Root.
