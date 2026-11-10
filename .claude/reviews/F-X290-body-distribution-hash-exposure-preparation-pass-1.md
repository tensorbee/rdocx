# F-X290, body distribution hash exposure preparation, pass 1

Source-only preparation against integrated canonical `4172e43f89f39cf4cde74af309e3547a6f0db172`. The equal-total body proposal is unchanged SHA256 `2e20d15e8adfe531bf0543ec3b41da1a19a3ed388bf4a31a49eac14ebbcc256b`. No product, generator, baseline, plan or registry changed. No import, build, render, extraction, hash/pixel execution or new measurement ran. The separate measurement-owner investigation is not duplicated here.

## Result

For the body-only proposal, the21 saved XML keys have a source-supported unchanged boundary. The remaining28 render hash keys and all seven pixel buffers are potentially exposed. This is an exposure envelope, NOT a prediction that all28 hashes or all seven buffers change. No exact changed subset or new digest is established by this pass.

All seven sample families contain ordinary main-body text inheriting the affected default font route. No whole sample can be proved outside the candidate merely because its title uses another family, its first blocks are tables, or its header is excluded. Conversely, source text/font inheritance alone does not prove that a particular shaped paragraph passes every proposed predicate or appears on page one.

## Actual key definitions

`scripts/hash_harness.py:32` declares the exact seven samples and three XML parts. `collect_hashes` at334 records seven keys per sample:

| Key suffix | Count | Source-only disposition for this body stage |
|---|---:|---|
| word/document.xml |7 | Unchanged control. |
| word/styles.xml |7 | Unchanged control. |
| word/numbering.xml |7 | Unchanged control, including the existing invoice null. |
| page1.png |7 | Potentially changed. Deterministic internal first-page raster,150DPI. |
| pdf/pages |7 | Potentially changed. Includes content streams from EVERY PDF page, not only page one. |
| pdf/bytes |7 | Potentially changed. Complete PDF digest. |
| pdf/resources |7 | Not proved unchanged by this pass. Requires separate resource-stream attribution if it moves. |

Thus the partition is21 source-supported unchanged controls and28 potentially exposed render keys, with49-key cardinality unchanged. It is not21 known unchanged plus28 known changed.

The seven names are exactly `feature_showcase`, `proposal`, `quote`, `invoice`, `report`, `letter`, `contract`. The key sets above mean their Cartesian product with the stated suffixes, not any additional samples or keys. Current `scripts/hash_baseline.json` contains49 entries and one null, `invoice:word/numbering.xml`.

### Why the XML controls are separable

`generate_all_samples.rs:61` saves DOCX at63 BEFORE deterministic PNG67 and PDF74. The proposed rule changes only private full-body line ascent/descent after existing restoration, with line-height bits, glyphs, advances, source and model unchanged. It does not change the constructors, XML writers, styles, numbering or sample generator.

The generator's insert_toc calls at173,825 and1490 build source/cache structures, not layout-derived page numbers: the existing implementation at `crates/rdocx/src/document.rs:48781` collects current headings, creates bookmarks and entry paragraphs, then invalidates layout. No rebuild_toc/update_fields call appears in the generator. Feature-showcase accessibility paragraphs at `generate_all_samples.rs:657` derive from the existing model/source audit at document.rs52863, not the proposed body-line distribution. No pre-save renderer is called by the generator.

Consequently, conditional on implementing ONLY this proposal and keeping those source boundaries intact, body paint cannot explain a change in the21 already-written XML keys. Such a delta must remain a blocker, not be absorbed into a render baseline update. This conclusion does not cover other F290 script/kerning mechanisms or unrelated composed changes.

### Why PDF resources are not simply fonts

`pdf_fingerprint` at `scripts/hash_harness.py:290` hashes every page's geometry/content for pages. At299 it hashes ALL non-content, non-metadata streams for resources. The latter is not a named-font or glyph-count projection. The proposal preserves actual selected faces/glyphs and should not need a font/resource payload change, but that invariant alone does not establish exact equality of every resource stream emitted by all seven complete documents.

No complete per-sample resource lowering/subset/stream join was performed here. Therefore resources are exposed uncertainty, not seven authorized expected deltas and not seven source-proved unchanged results. A later moved resource digest needs its actual stream-level cause. Do not call an unchanged requested family sufficient proof.

## Default and caller-font route

The generator supplies no caller font files, embedded-font installation or aliases. Both exported render calls are explicitly deterministic. Native PDF at `document.rs:51505` and PNG at51786 call `layout_for_options(..., true)`, which selects the bundled deterministic route. No system discovery is authorized for these baselines.

All constructors reach `CT_Styles::new_default` at document.rs24968. Feature showcase explicitly uses Minimal at generate_all_samples.rs101. The other six use Document::new, which selects WordCompatible at document.rs24955 and extends common styles without replacing the docDefaults used by ordinary Normal text. `rdocx-oxml/src/styles.rs:1904` sets Latin Calibri,11pt, with auto/nonexact spacing at1913. The rule is therefore not confined to a native reproduction fixture or legacy compatibility-mode document.

`FontManager::new_deterministic` at `oxml-layout/src/font.rs:1063` loads the bundled database. Resolution at2417 first respects actual selected caller/alias sources when present, then the mapping at3887 sends Calibri to Carlito. The generator has no such overriding sources. The exact Regular bytes are bundled at `bundled_fonts.rs:40`, SHA256 `b4ff23ba370cc95a3c349336b73f9c28514a1371210f89832efc85c4b1ea7131`, equal to the retained static-font receipt.

That receipt records Carlito Regular UPM2048, hhea1536/-512/452, Windows1950/550 and no USE_TYPO bit. Its table inventory is the static nonvariable face already used by the proposal. The existing Word tuple test at font.rs4314 remains1950/550/0. Those facts support exposure to the proposed equal-total distribution. They are not an execution of the new helper, a resolved FontId trace for these samples or proof of every paragraph predicate.

The finite proposal still requires actual ordinary horizontal body context, no active grid/frame/border/anchor/field/annotation/script/position authority, uniform actual FontId and size across the complete nonempty paragraph, admissible static physical tables and exact current tuple/total checks. Unsupported or unavailable facts keep the old route. Tables, furniture, notes and other excluded callers stay old route. A document containing excluded content can still have eligible body paragraphs.

## Seven-family source witnesses

The following are concrete main-body exposure candidates, not claimed measured activation or complete page assignments. All citations refer to `crates/rdocx/examples/generate_all_samples.rs` at the pinned source.

| Sample | Concrete ordinary body source | What remains unproved |
|---|---|---|
| feature_showcase |149, one13pt Normal-family cover run. Also plain alignment paragraphs at182. | Actual complete shaped/annotation predicate and page-one paint. Background, mixed-format and field paragraphs are separate. |
| proposal |818, one12pt date run, and ordinary summary text at830. | Actual predicate/page assignment. The custom Georgia title does not cover these runs. |
| quote |1013, ordinary address text. | Actual whole-paragraph eligibility and first-page output. Helvetica title and shaded tables are separate. |
| invoice |1409, ordinary Bank text after tables. | Especially whether eligible body text is on page one. Table-only-looking first blocks do not prove the entire PDF or first-page raster unchanged. |
| report |1483, one11pt prepared-by run, and summary body at1495. | Actual predicate and page-one paint. Georgia cover titles and images do not select their face for these runs. |
| letter |1728, ordinary sender name. | Actual produced predicate and rendered occurrence. Raw header/footer remain excluded. |
| contract |1874, ordinary introductory agreement paragraph. | Actual whole-paragraph/font predicate and page assignment. Mixed employer runs and the Georgia title are separate. |

These witnesses refute a whole-family ineligibility claim. They do not justify saying exactly which page content hashes, PNGs or resource streams will move. The proposed equal-total/pitch invariant does not itself prove pixel equality: a baseline can move while line advance and page size stay equal.

## Seven pixel controls

`scripts/golden_png_harness.py:23` names the same seven samples. Its rasterizer at106 uses actual PDF page one,150DPI and the pinned Poppler version. This is distinct from the internal PNG hashed by hash_harness. The current manifest records1275x1650 for every sample, matching Letter geometry, and exact RGBA digests.

All seven RGBA buffers remain potentially exposed. No one-to-one digest equality between internal PNG and Poppler raster is assumed. In particular invoice's potentially affected later body text does not prove its page-one pixel buffer changes. Conversely, header/table exclusion does not prove that buffer unchanged without page/occurrence closure.

The unchanged page-size and DPI policy predicts unchanged dimensions, which remain hard controls. The zero-difference pixel requirement is unchanged. Native0.5pt acceptance, equal natural total and a close font metric do not create a pixel tolerance or permission to regenerate all seven golden entries.

## Minimum sufficient prebaseline declaration

The current F290 Hash harness section at215 requires expected keys and a labelled intentional behavior commit before baseline adoption. `.claude/commands/verify.md:132` requires the reported delta to match the declared delta. HLD12:1904 retains the reviewed reason and merge-blocking unexplained-delta rules. Neither an exposure envelope nor a successful generator is an exact expected-delta declaration.

Before any baseline adoption, the body-stage declaration must therefore:

1. Name this exact source-field body rule separately from kerning permission, script sizing and any F288 change. Preserve the49-key/seven-pixel cohort, deterministic font policy, original sources, pinned rasterizer and unmodified harness.
2. Retain all21 XML keys as unchanged controls. Name the exact expected changed render-key subset, with per-sample actual face/domain/page or full-PDF applicability. An uncertainty label on all28 render keys is not approval to update any arbitrary subset.
3. Name the exact expected changed pixel sample subset separately from hash page1.png. Retain dimensions and exact unaffected pixel controls. Do not infer page-one membership from a later body witness.
4. Explain any pdf/resources movement by its actual stream cause and preserved face/glyph/source invariants. Until that cause is closed, a changed resource digest remains unexplained rather than automatically expected.
5. Bind the final source, actual successful ordinary artifact/config/fonts/outputs, labelled expected-delta commit and independent review. Preserve every unexpected or undeclared check failure. No failed first check becomes a retroactive clean pass because a baseline is subsequently rewritten.

This pass does NOT supply the still-missing exact changed subset. It establishes the smallest source-supported invariant partition and the necessary attribution boundary. If exact exposure cannot be closed before a check, that check's undeclared delta remains an actual failure, with any later declaration handled as a reviewed amendment. This is technical readiness debt, not a user preference or a request for a new campaign. Root owns adoption and scheduling.

No baseline update, body-rule approval, feature claim or final qualification follows. Original F290 fiveK1/line-number, superscript, F288/F289 and all independent final obligations remain.

## Source and control pins

- Generator `4834205c6265b4ed57df698a3d4d2f53b8e7741eff8a6a64518f8a5f36cc15a6`.
- Native document `b08fbfb2e3768adf9c1cf8e4a6e5e2911fc5a7226724f5cc9a9a3bf5ed7e3be8`.
- Default styles `5b4164ab928e27dfbff552ab8a6345df2755f366ae7006da86c539d81d469d76`.
- Font implementation `ec37e321714d850852c278af262ab0ff2bfe74dca1bd8df30a140690d29a4469`, bundled list `9b65a03d9bc990dc40827723a059a7e6837f4c49075596d55c313e56f79f3981`.
- Hash harness `0d968b4bc9bbe931df6ba3a7a2192d048b5731b8584254206d67a96cf179adac`, baseline `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`.
- Golden harness `eb040909ffa52f4225f5a5aa2be16475208db214cc9d5f587ea235ce6ee2382a`, manifest `ad39a9f4d2d43eaecaf9184c8e5226277102f4c2b80428ae8657ed49bcfaa378`.
- Current approved F290 plan `d4fb7bed4d5261a7741777069bee05c4f3250289db7c219052ff1f914c927694`.

These are source/control identities, not current render/build receipts. Revalidate applicable identities and the finite implemented predicate after later source integration, without relabelling this preparation as final artifact proof.
