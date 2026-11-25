# F-X395, Q959 minimal joined-layout contract, pass1

**Reviewed**: the selected51-line amendment at .claude/plans/F-X395-design.md:642, full plan SHA a4110cbb4ee0cf2da52b7caf45f07a670e8f271e5e8144d33d6940f7007de56f, against original A1-A9 and actual engine, block, paginator and source contracts.

**Verdict**:0 defects,0 smells,0 nitpicks. No unresolved callable or transport seam was found in this selected minimal contract. This is an independent design assessment, not implementation approval, a full microscope or runtime acceptance.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Contract and caller assessment

- The cause and proposed input are concrete. Current engine.rs:159 inserts flattened prefix runs into a receiver clone, and :5289 obtains that prefix through accepted_view before :5312 passes the receiver source. The proposed original borrowed paragraph plus its existing path-derived node at plan:656 uses available body_layout_items/source lookup operands. project_paragraph_runs at engine.rs:2442 already returns ordered original typed runs with ordinary/hyperlink indices and revision/control marks. It preserves Field carriers. The one Some caller and explicit None behavior at plan:658 close the selection boundary without inventing a registry node, a synthetic source paragraph or new provider API.
- The per-part source map is a reuse of a real policy, not a new correspondence claim. SourceRegistry::register_fields at engine.rs:685 reserves node-local Field preorder from source_runs and retains instruction/lock/cache context at:738. Existing shaping builds the corresponding source-run map at:12860, validates/clones/normalizes at:12903, extends that local map at:12932, computes current fields at:12955, prepares stored caches at:12977 and expands at:13011. Plan:650/:660/:662 keeps these phases and source operands within each actual original part while retaining one combined flow. It expressly leaves the unjoined descendant and cache guards unchanged at plan:652. The withdrawn arena, new registration entrypoints and sequence changes are not latent implementation requirements.
- Source coordinates and rendering order remain distinct. Plan:666/:668 uses each occurrence's original node and its own scalar counter, while the concatenated order only drives line flow. This matches HLD08:47 Unicode-scalar source intervals and HLD08:2885 independent node-local FieldSource preorder. It preserves ordinary/generated source distinctions, note references and stored/computed field context. Each original paragraph's actual local hyperlink vectors supply destinations, as required by plan:670 and the current engine.rs:12845/:13065 lookups. No text or equal-ID selection is introduced.
- Receiver-only geometry and marks are specified. The real main-body join predicate at engine.rs:5280 excludes prefix equations/bookmark markers. Plan:672 confines equation/bookmark dispatch and final flush to receiver-local boundaries and indices, and keeps paragraph style, mark formatting, numbering, section, navigation and body_index on that receiver. Original ProjectedRun properties and force/revision marks at engine.rs:91 still travel with the original run. The contract does not independently lay out prefix blocks or apply a prefix paragraph style to carried text. Plan:684 retains receiving body-fragment geometry separately from each glyph's original source.
- The drawing handoff has an available producer and consumer. collect_anchored_drawings at engine.rs:15624 and register_text_boxes at:863 both enumerate the same original paragraph's project_paragraph_runs and each run's drawing order. The selected collector at plan:678 receives that original part and node, returning actual appended drawing/paint ranges. Plan:680 binds only those ranges through a substantive private factoring of the existing bind_text_boxes at engine.rs:800, retaining exact coverage/count/variant and nested-body rebinding checks. There is no painted-coordinate, label or picture-ID recovery. Missing-media image placeholders and shapeless omissions remain the existing collector/registration behavior, not a reason to manufacture an association.
- Cache and paint closure are explicit. The current single-owner cache path and rebind_paragraph_source at engine.rs:9345 can overwrite text, Field and note sources, including reflow content. Plan:682 bypasses those operations for the genuine multi-owner branch while preserving all None keys/predicates. Its private outer override is consistent with the existing three-state ParagraphView interface: ordinary Some(current_node) retains the old override and joined outer None preserves per-item sources. ParagraphView::source_node at block.rs:1684 and paginator.rs:5993/:6075/:6086/:6096/:6430 are concrete text/Field/note/multilingual/reflow consumers of that interface. The proposed and_then implementation retains its existing return shape. No provenance is invented when actual nodes are absent.
- Scope remains bounded. Plan:688/:690 selects existing engine.rs/block.rs and test modules, with no public/lower API, new module, retained Field arena, source flag, changed sequence algorithm or new formal dependency. HLD08 records source versus receiver placement. HLD10 exporter precedence and physical handle/read-only rules remain. Original criteria at plan:139 and the branch/consumer matrix retain link semantics, current authority, marks, exact raw inputs, drawings, unjoined controls and joined source axes.

## Evidence and remaining qualification

The actual inspected worker source was engine SHA35917109354f20ad1258a0a3d65dfe959a70e617c47de5b0f741ea0b27fd96d1, block SHA94ce6f9b6144a71c7040ea69b5ec9d2cbcfaf0ccaa91d3aa205b56aeca9ee43a and paginator SHAef48082e1718a7b61360d4fa97c84d1ea3d137d9b378a74e2dac12bf511e40be. The amendment is not implemented in those files. Existing ordinary-P and joined-Field first-frontier reports are retained as context, not re-executed or newly authenticated runtime evidence in this pass.

Plan:692 correctly keeps actual fixed ordinary P/Z/Q and original A9 stored/computed/current/locked/multi-run/code/property/drawing/join qualification due. The same original per-part unjoined helpers may reveal an actual further mandatory-case failure once exercised. That would require its real first Result and operands for normal classification, not a guessed latent identity repair, a new refusal waiver or approval of the withdrawn graph design. Actual source indices, generated None, Field ownership, navigation, nested anchor binding, cache/paint/reflow, no-mutation and both logical/physical axes must be checked on the implementation.

No compiler, test, layout/render or external oracle ran. No native parity, full suite, hash baseline, LOCAL, integration or final gate is claimed. Only this review file was written. F397 and all product source remained untouched during the review. Return to INT for disposition.
