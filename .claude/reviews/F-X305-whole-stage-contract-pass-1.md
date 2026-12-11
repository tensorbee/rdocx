# F-X305 whole-stage source contract review, pass1

Independent reviewer: cell_picture_review. Preparation author: s96_parallel_readiness, as confirmed by Root during this pass. This reviews the new whole-stage successor, not a production implementation or a fresh independent approval of this reviewer's original batch-B draft. No source, candidate, canonical plan, feature, fixture or runtime changed.

## Verdict

One defect, zero smells, zero nits. D305-W1 blocks exact per-font loan/callable closure. Other new stage/source/resource clauses have no additional finding in this bounded audit. They remain unimplemented and unexecuted. Zero additional findings is not compiler, Send/Sync, byte-equality, memory, LOCAL or whole-story approval.

## Exact custody and scope

Reviewed complete `/private/tmp/s961-f305-whole-stage-contract-1/REPORT.md`, SHA256 `07a0164f305a6c0ee4a9190a7cc22a012dd6276a7c01753057e96d59f3a1be46`,18448bytes. MANIFEST SHA256 `deb456f8f3663a2522ef5b94b7a93e94a1d6cae630c509a5184d668cb4a9e789` authenticates both members. SOURCE_PINS SHA256 `54d5282b4fbbf17f8242107455865f1a9af0206fb3920c9897832c5808b8e524` has24 actual source/prior-study pins. Both manifest members and all24 pinned files matched their sizes and hashes during this pass. Canonical F305 draft is `bb38d3d356d65b485d3c03ff4498357b216cf605c235d88fd5009fcd4ce2791f`.

Read actual prepare_fonts/prepare_font, PDF image/reference planning, font/image deflate, page content/resources/frontier, raster selected/legacy/TIFF/encoding, walker and tagged-structure ownership. Read the complete current F305 contract and microscope guidance. Original fixed-sink/static-font/FilledRect studies remain rejected alternatives as explicitly stated by the successor. Their old restrictions are not applied as secretly required implementation kernels. Root's selected resource meaning is max2 active jobs, bounded pending results, unchanged real input/request limits, explicit actual workspace and final qualified memory. This review invents no portable per-job heap ceiling or new numerical threshold.

Only source reads and stdlib hashing were performed. No product import, font/parser/ZIP operation, encoder, thread, control, controller, compiler, native application, timing or RSS observation ran. There is no executed build/type failure to report.

## Defect

### D305-W1, the unchanged per-font function requires an exclusive usage loan

Citations: `/private/tmp/s961-f305-whole-stage-contract-1/REPORT.md:13`, `:25` and `:39`. Actual owning source: `crates/oxml-pdf/src/font.rs:415`, `:419` and `:427`.

The successor requires unchanged preparation calls and describes workers as borrowing immutable inputs. Its concrete per-font paragraph then justifies independent capture by saying prepare_font takes a shared reference. The actual callable is:

```rust
pub(crate) fn prepare_font(
    font_data: &FontData,
    usage: &mut FontUsage,
) -> Option<PreparedFont>
```

The existing preparation loop obtains that usage from the mutable BTree traversal. A shared `&FontUsage` captured under the stated unchanged-call contract cannot satisfy this real signature. No exact disjoint mutable-entry capture/release roster is provided to reconcile the discrepancy. The function body currently reads usage to produce the subset/CMap/widths and clones, so this finding does not assert that it mutates global state, races, or has failed compilation. It identifies a concrete incorrect callable/loan premise in a source contract meant to be implementable without inventing a different signature.

Required finite closure: preserve the actual callable and explicitly obtain two disjoint value loans from the real BTreeMap.iter_mut iterator for one pair, move the later exclusive loan into its owned scoped worker, use the earlier distinct loan on the caller and retain both real source/usage owners through the actual join. Release the loans at the bounded pair frontier before advancing the iterator or publishing/starting another pair. Thread-creation failure must recover the same jobs/loans without duplicate preparation. Keep existing missing-font lookup, Option-to-MissingEmbeddedFont mapping, BTree order, earlier prepared insertion/panic frontier and actual first outcomes. No cloned usage, shared mutable reference, unsafe alias or new public API is needed.

Root confirmed this as the selected remediation direction during the pass. That message is not an edited candidate, affected review or implemented fix. The author must seal a separate exact-loan successor. This review makes no repair and does not close D305-W1 from a future intention.

## Checked with no additional findings

### Ordered two-job window and real frontier

The new contract at REPORT:15-19 permits only one later worker plus the earlier caller, fallible creation before either body, explicit join and sequential fallback. It includes each earlier operation's original consumer/publication frontier, not just ordered compute results. This is necessary for actual prepared-map insertion at font.rs421, font stream writing at writer.rs782-794, color XObject writing810-820 and page dictionary/resources through writer.rs956. The page resource/annotation construction is genuinely later than build_page_content. A later panic must not win over an earlier consumer failure.

No new result-error conversion or panic-hook policy is proposed. Existing allocation/abort channels and final memory limitations are explicit. The report does not claim timing-independent allocator/OOM equivalence, automatic Send/Sync proof or an executed unwind control. Zero findings here is contract assessment only.

### Font/image/page preparation and mutable writer exclusion

Actual font usage collection, duplicate-FontId last selection and BTree preparation order at font.rs403-423 remain before PDF allocation, apart from the exclusive-loan defect above. Actual instanced_face, subset/subset_with_variations, CMap, widths and clones at font.rs427-476 remain the jobs, with no simple-glyph-only or static-font shortcut.

Actual PDF reference order is distinct from font preparation order. writer.rs505-511 allocates using layout.fonts order, and image allocation at545-558 follows actual successful decode. The contract preserves both, along with alpha/gradient/structure planners. Same-font subset/CMap and same-image RGB/alpha pairs retain their original per-entry prelude and consumer positions at writer.rs782-835. JPEG remains pass-through. There is no worker-owned mutable Pdf or Ref allocator.

PageContentResources at writer.rs1161 and build_page_content1171 borrow immutable prepared maps/structure and build a local Content/EmitState. PreparedStructure's fields at structure.rs21-28 are immutable retained lookup/maps, while its write operation takes a mutable Pdf separately. This supports the proposed separation of pure content construction from serial emission. Actual target Send/Sync compilation remains due. No cache, model or Field authority is supplied by parallel completion.

### Decoder and raster lifetime/domain

The public walker at output.rs483 supplies short callback loans and recursively flattens Group/MarkedContent. The candidate correctly does not collect escaped callback references. Its initial direct-page qualification and bounded lookahead can borrow actual slice entries while preserving the real empty-Text skip and element ordinal at writer.rs529-538. Full nested/unknown pages keep the old walker. Failed sniffed decode retains Option skip and consumes no object references. decode_image at image.rs62 remains the real PNG/JPEG/EMF/MIME dispatcher.

Raster render_pages143 validates once before selected-page work, retains requested order and duplicate/out-of-range refusal at175-204, and uses the full existing render_selected_pixmap205 followed by PNG or JPEG218. Actual pixmap/background/element rendering at raster.rs276-304 remains inside the job. The candidate names a finite direct eligible domain and leaves unknown/nested/effect branches sequential until their actual source contract closes. It does not refuse the document for missing eligibility. Legacy single/all-page Option/filter_map behavior at raster.rs123-137 and sequential TIFF remain explicit. No fixed JPEG sink or changed quality/sampling/std feature is smuggled into this successor.

### Resource/lifecycle and A1 through A5

REPORT:57-70 separately accounts borrowed inputs, active workspace, one later pending result, accumulated original output and scheduler stack/capture/join/unwind state. It names hidden codec/subsetter buffers, finish copies and real capacities rather than deriving RSS from output length or fixed struct size. New retained caches/global pools are excluded. Max2 jobs and max1 later pending result do not claim all old output disappeared, raise existing quotas or substitute for F286 acceptance.

A1 is represented by real font/page/image/raster activation. A2 retains serial resources/IDs/byte order. A3 retains original first error and no public partial return. A4 requires stalled-earlier bounded pending/workspace observations. A5 retains default-off explicit opt-in recipes, wasm sequential, held/callback/layout boundaries and no unsafe sharing. The source control descriptions at REPORT:74-83 require actual full semantic/byte outcomes before work predicates, including ordinary/variable/compound fonts, alpha compression, complete page resources, invalid/skip images, request refusal and whole-frontier panic discriminators. None is falsely called executed or a genuine predecessor RED today.

The original complete feature-on/off regression/hash gate,49 keys/seven pixels, installed/CLI/typing/concurrency, no-default/WASM, native/schema/archive/font/image corpus, F286 mandatory/equivalence/omission/history/calibration and consolidated elapsed/RSS gates remain pending. Earlier fixed-kernel/size language in the current canonical draft requires explicit Root reconciliation with this resource-policy successor before adoption. The report says so and does not silently rewrite that contract.

## Other categories

- Correctness/panics: no additional finding beyond D305-W1's concrete callable/loan contract. No implementation or executed panic was reviewed.
- OOXML/Source: zero findings. Layout/pagination/Field/Source/resource preparation remains sequential and actual readers/admission are retained. No XML schema or opaque preservation rule is altered by this proposal.
- Tests: zero additional findings in the proposed finite discriminators. Actual controls, artifact membership and final evidence are unperformed.
- Structure: zero findings. No project scheduler trait/generic, module, pool, public API or hidden default recipe is selected.
- Smells: zero.
- Nits: zero.

## End of pass

The review ends at this report. D305-W1 needs a separate author successor and affected independent review. Root owns adoption, canonical reconciliation and every implementation/execution lease. No remedy was made during this audit.
