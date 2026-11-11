# F306 finite whole-contract source review, pass1

Independent review of scope_successor_design_review's proposal. I did not author this packet. Verdict: **1 defect,0 smells,0 nits**. D306-I1 blocks the selected successful image-dedup fallback contract. No product failure or executed counterexample is asserted.

Reviewed complete `/private/tmp/s961-f306-finite-whole-contract-preparation-1/REPORT.md`, SHA256 `725da8d41b914e8d87ca338b3ca2da80d77eca360b73696e6d6e75c7f5e8f2cf`, and all checkpoint, applicability, callable, pin and handoff records. MANIFEST SHA256 is `1b030b8e5ad07f258ca2207483e2a665b8f9c88cd5ba70b7047e5293e33d113a`. All8 members and23 current source/input pins match actual lengths/hashes. The recorded checkpoint F300 metadata drift is preserved and matches the current04cea8bb plan. Read current canonical F306/F300/F286 and affected F301 owner policy, actual Word constructors/staging/cache routes, Engine remap/restart admission, PDF font/image/writer and pinned decoder/predictor APIs. F300's actual provider is still required, not supplied by approved source design.

No source, canonical plan, candidate packet or fixture changed. No product/parser/decoder/font operation, import, compiler, prototype, test, controller, native render, timing or RSS ran. An initial stdlib pin-reader expected a dictionary but received this packet's list and exited with AttributeError. The corrected source-only reader authenticated all23 actual rows. That audit utility mistake is not a product outcome or execution gate.

## Defect

### D306-I1: optional identity-index enrollment can abandon the selected image identity

Citations: `/private/tmp/s961-f306-finite-whole-contract-preparation-1/REPORT.md:69`, `:71`, `:73` and `:111`. Original selected behavior is `.claude/plans/F-X306-design.md:32` and its A306-3 row. Existing owning publication is `crates/oxml-pdf/src/writer.rs:541`, `:545` and `:549`.

The proposal first requires one image entry/XObject and optional SMask per exact successful encoded/MIME/route identity, with every later exact occurrence mapping to the first physical owner. Its A306-3 control retains that selected behavior. However line73 permits OPTIONAL bucket-index reservation failure to leave the successful entry uncached and use the OLD per-occurrence path. The old owning source allocates a fresh image/mask ref and pushes a fresh entry at each successful occurrence. Therefore this fallback can successfully emit multiple XObjects/SMasks for the same selected identity, rather than merely doing more lookup or decode work.

This is a source-level conflict between a semantic output requirement and an optional acceleration fallback. A digest bucket/index may be optional without making its selected output identity optional. The current text does not define a complete first-owner search fallback or a narrower explicit identity-admission policy which reconciles A306-3 and the declared delta. Its sentence asking that fallback encoding be reviewed later does not close the complete contract submitted here.

Author remediation must specify the actual fallback identity behavior and required output controls, then Root must reconcile it with the sole selected contract. A complete slower first-owner comparison is one possible technical direction, but no repair is made or approved by this review. In particular do not treat index enrollment as Source authority, rerun a successful decoder merely to enroll a key or silently erase the one-resource criterion. Add a finite enrollment-decline discriminator comparing source placement, first owner, XObject/SMask multiplicity and declared output, after ordinary semantic success.

This finding does NOT impose a universal allocator/OOM byte law, a portable per-job ceiling, new resource cap or predesign runtime experiment. It concerns the proposal's explicit successful optional-decline path versus its selected output. No actual reservation failure, rendering error or runtime dedup result was observed.

## Checked with no additional findings

### Dense names and duplicate source/ref rules

The map is tied to first DISTINCT contributing ID in actual layout.fonts order, while actual font preparation retains last duplicate source and BTree used-ID order at `crates/oxml-pdf/src/font.rs:403`. The existing ref allocation loop at writer.rs506 really allocates five refs for each contributing occurrence and overwrites by ID. Preserving that loop avoids an unrelated duplicate/ref-allocation change. Both Text and MultilingualText emitters at1339/1419 and the page font dictionary886 receive the same name map through existing PageContentResources/EmitState. Actual glyphs, remapper, face/variation/synthesis and held layouts remain unchanged. Arbitrary/missing/unused/duplicate sources and nested carriers are represented by meaningful proposed controls. Resource naming is an intentional PDF delta, not neutral code movement.

### Deterministic engine owner and current callables

The proposed owner matches the real cold miss at document.rs27873 and separate unchanged-result Arc hit. Input construction still precedes taking the new slot. A successful local attempt includes current pair permission, actual reusable-engine layout, annotation and result Arc before the engine is retained. Layout/annotation/unwind failure drops that attempt rather than storing failed history. Earlier input failure can retain the previous successful engine without turning it into proof of the new input.

The lifecycle map covers actual new/open/staging-clone constructors, invalidate_layout, StagedCommitOrigin8136, take_staged_commit_origin27158, finish_staged_candidate27177 and its direct callers plus commit_staged_mutation27203. Stage movement follows actual same-receiver ownership, not a clone/shared cross-document engine. Successful normalized save/to_bytes replacement stays a cold reopened owner. Existing role-specific public transfer methods51143/51175/51211 do not transfer the new slot. Tracked/nonempty-caller/measurement routes stay separate. The existing lock-order and actual Result/consumed-receiver boundaries are retained. Source roster and actual all-target compilation remain implementation obligations, not claimed observations.

### Final map and held-page compatibility

`FontManager::every_loaded_font_is_current` at font.rs2199 already checks dense IDs AND full current resolution order. The cited existing reversal test is therefore a regression anchor, not invented F306 RED. canonicalize_layout_fonts at Engine8013 actually seeds current order, adds referenced IDs, reads real font_data and rewrites only current result pages through Arc::make_mut. Returning that same completed persistent-ID order is a concrete extension, not a new selection authority.

Adding final result_font_ids equality at the old final-page restoration6242 retains old retained-context, trace, source, reuse and policy predicates. Raw persistent-ID pages and old held public result pages are not rewritten. A mismatch keeps the already-remapped new page. The fast all-fonts-current branch remains its real old conversion with an identity mapping, not a forced slower parse path. Added Vec capacity and changed representation remain charged under the same restart/aggregate rules, with unknown/saturation declining retention. No additional budget is granted. A reachable real mismatch control is still required if claimed as a bug fix, unreachable mismatch must remain labelled defensive. Compatible actual reuse remains a positive obligation.

### Exact image proof and PNG interpretation

Apart from D306-I1, exact MIME/selected route/immutable byte equality and collision comparison are coherent identity facts. MediaId/dimensions/relationship IDs are not substituted. First physical occurrence and current collection/emitter ordinal quirks remain explicit. F301's owned Arc/MIME rows are not assumed implemented, and its actual already-saved decoder work is not credited twice. Short public walk callback loans cannot escape. Current-source ownership transport must be concretely compiled when implementation selects its actual integrated F301 state.

PNG ordinary decode remains first at image.rs62/96. The proposed qualifier is stricter ONLY for optional predictor encoding: exact container/chunk sequence,8-bit noninterlaced gray/RGB, no transparency/ancillary/profile/unknown transform, actual dimensions, complete zlib input/output/checksum and actual unfiltered row equality against the ordinary decoded pixels. The expected+1 sentinel detects extra decoded bytes. Filter0..4 and inherited old loose-filter behavior are distinguished. It does not claim the old decoder validates CRC or has an invented general PNG byte ceiling. Full alpha/palette/Adam7/loose-valid/unknown fallback remains the actual raw writer. Keeping decoded pixels beside IDAT is accounted rather than falsely moving out of an Arc.

Locked miniz core::decompress accepts the proposed fresh state/full-input/fixed output flags, and pdf-writer0.15.0 supports Predictor::PngOptimum, Colors, BitsPerComponent and Columns through actual DecodeParms. IDAT output changes compression semantics intentionally and keeps width/color/alpha interpretation. Additional inflate/unfilter work is counted. The optional proof's explicit fallback is not called proof of universally identical compressed bytes or speed. Its actual byte/pixel/resource/error and local/final qualification remain due.

### F286 transport and remaining gates

The new retained DeterministicEngine endpoint is separately named, with constructor/slot/seed/carry/drop coverage and immutable startup-policy transport. Completed result hits stay hits. Omission runs the mandatory fresh local deterministic Engine on a real miss and drops it, rather than reconstructing history or clearing unrelated caches. The F301 registry constructor flag must reach BOTH retained and omission temporary constructors. Original isolated/All roots remain independently suppressed. No current F286 failure is renamed fixed.

Current25 Native selectors plus BindingPieces,31/30 mandatory identifiers, retained/shared/loan/transient/inline graph census, activation/absence/clone/reopen/history/calibration/RSS and original final subjects remain. Source design is not actual provider completion or new retention evidence. No universal allocator layout law is demanded before design. Target capacities/charges and actual modes remain implementation/final gates. A1-A5, installed/CLI/WASM/Native/font/image/package/schema/oracle/hash49/pixel7 and consolidated numerical riders are preserved. Exact changed PDF keys must be source-mapped in their labelled behavior commit, without blanket baseline recording.

## End of review

One source-contract defect, zero smells, zero nits. No other category has an additional finding in this bounded pass. Preserve this packet/review and all old failure history. Author remediation, affected independent review and Root adoption are separate phases. No fixes were made. Review ends with this file.
