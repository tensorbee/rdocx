# F-X290, single-run superscript stage, source-only proposal1

Status: a concrete finite sizing/baseline direction exists, but no complete production amendment is closed. The precise remaining consumer gap is caller-width measurement of the changed paragraph height. No implementation or execution is authorized. This is author design preparation after the completed body-distribution review, not a product review or approval. Only this proposal file is written. F288 remains frozen during this preparation.

## Actual source and retained producer facts

The original `native-refresh/f273-k1-r4-furniture-schema-order-v3/inputs/k1-threshold-4.docx` has SHA256 `530f7057ca692b9c462eaf61ef01a8927aea01998647f9a161df60bd016b4fa7`. A stdlib ZIP/XML inspection confirms one direct body paragraph with no pPr and exactly one run/Text: AVATAR To. Its direct RPr has Carlito ASCII/hAnsi, kern22, sz22 and superscript. No frame, field, note, ruby, object, explicit position, revision, control or compatibility setting appears in that source. Document member SHA256 is `e013c311f565acbaf6cd6fab6a3447e475bfe1d56d3446abeb9c1a363af38ec6`. This is byte/source inspection, not a new typed-product observation.

Styles member `ceb9612da985b99a8a76caffe7d46a0dfd94fbbe166a6b3e95d0fedcb71934cb` supplies nominal mark size22half-points, Calibri ASCII/hAnsi and default paragraph after160/line259auto. Default Normal adds no properties. Thus the mark's nominal source size can agree with the script's nominal size without pretending the mark's physical face is Carlito. Actual existing font resolution must decide that face. Retained native script Carlito and endmark Calibri are separate physically joined resources, as recorded in rendering/native-fact-successor-1/REPORT.md:9 and:29.

Native glyph baseline77.76, em6.96 and endmark baseline82.8, versus current library74.44471/em6.38, remain the existing observations. There is no new extraction or Word run. Static Carlito OS/2 YSize1331/YOffset976/upm2048 at nominal11 gives exact7.14892578125/5.2421875pt. The proposal below deliberately considers7/5pt as intended checked half-point policy. Neither XML storage units nor those existing observations prove that Word performs this rounding. No0.24 grid or fitted intercept is selected.

## Smallest structural source domain to investigate

Use explicit actual ordinary main-body horizontal source context, transported through the private body helper/key rather than inferred from a source ID, part name, text label or FontId. Keep furniture, cells/tables, notes, text boxes, rotated sections/paragraphs, frames/drop caps, grid and unclassified low-level consumers old.

An initial source domain can require all of:

- Exactly one physical direct run and no paragraph hyperlinks, comments/bookmarks, raw children, content controls, revisions, equations or rubies. Exhaustively inspect CT_P's actual fields at `crates/rdocx-oxml/src/text.rs:17196`, not only accepted_text or its projected run count. The source's absent pPr is a legitimate conservative initial restriction, with the fully resolved PPr still checked for ordinary no-frame/no-border/no-numbering/no-grid semantics. This does not purport to support every properties-only paragraph.
- That run contains exactly one nonempty Text leaf with at least one ASCII letter and only ASCII letters/U+0020, with no controls, alternate drawings, raw children or raw positions. CT_R and RunContent are concrete at text.rs9642 and9059. The actual root reader records no synthetic canonical-w slot for raw-free ordinary text at10464. Do not weaken a failed actual positive premise or interpret arbitrary raw XML as plain.
- The actual effective run RPr at engine.rs11929 resolves superscript, positive sz in authored half-points and absent position. Use a finite prototype comparison allowing the existing font/style/size/kern members needed by this source, plus preserved namespace-only font metadata. Explicitly exclude caps/smallCaps, RTL/complex/East Asian layout, emphasis, spacing/width scaling, borders/effects, hidden state, property revisions and opaque children. All future/unproved fields keep the old route. The actual mark RPr at12826 must have positive nominal size equal to that source nominal size, no script/position or unsupported decoration state. Do not infer absence from a zero resulting baseline shift.
- No active character/line grid, automatic hyphenation or special layout minimum. Only ordinary positive finite Single/Multiple spacing with absent/auto rule need enter this first stage. Exact/AtLeast/unknown spacing may conservatively remain old. No mixed-run, mixed-script, subscript or explicit-position support is inferred.

These predicates use already read typed state and normal style resolution. They grant no Source authority, alter no XML admission and must not bypass any full reader/error path. Actual first positive activation on the pinned original and retained modern/kern-off derivatives remains required after a reviewed implementation. This proposal has not executed that product predicate.

## Checked intended sizing rule

Resolve no new family. Use the FontId already selected by the existing per-run source path at engine.rs12038. Read its actual immutable FontData/index through the existing accessor at oxml-layout/font.rs3521. Require a static, nonsynthetic, nonvariation face with supported raw/typed OS2 and usable positive unitsPerEm. Unknown versions, incomplete fields, variable tables, synthetic styles and unproved codepage/metric context stay old. Physical recommendations are not a font-name decision.

For actual nominal half-point integer N and positive signed table values YSize/YOffset, perform checked widened integer arithmetic:

```text
display_half_points = floor(N * YSize / unitsPerEm)
rise_half_points    = floor(N * YOffset / unitsPerEm)
display_points      = display_half_points / 2
rise_points         = rise_half_points / 2
```

Require positive nonzero results, display strictly smaller than nominal, supported positive recommendation ratios and checked representability before conversion. Preserve the horizontal source position and introduce no x-offset rule. A nonzero recommended x-offset can conservatively decline. HalfPoint is u32 at `crates/oxml-core/src/units.rs:76`, so widening/checking precedes multiplication and conversion. Do not call from_pt on the unrounded floating product or use an epsilon. For Carlito N22 the integer quotients are14 and10, giving intended7pt/5pt. This is a proposed finite engineering rule, not established Word rounding.

P1-P7 nominal kerning remains derived from unchanged effective RPr before this display substitution. Its actual threshold owner is `style_resolver.rs:723`. Do not rewrite sz, kern or source text to obtain a flag. The duplicate stored/Field script path at engine.rs12480, subscript and all excluded source contexts retain0.58/0.33 and current behavior. The literal ordinary script branch at12015 also remains the complete old fallback.

## A viable late insertion, preserving actual early work

Changing size before the actual mark metrics are available risks a half-transformed fallback. It is unnecessary. Keep current per-run resolution,0.58/0.33 provisional metrics/shaping and all normal Source/Field preparation in their original order. The real nominal paragraph mark is resolved at engine.rs12995, before the required final shape_word_multilingual_items call at13066. At that later boundary the complete ordinary source, effective mark RPr, actual optional mark tuple, one real InlineItem::Text and its WordInputOrigin::Text/no-annotation producer can be proved together.

Only after every sizing/source/mark guard succeeds may this candidate replace that actual base segment's size, rise and actual shared ascent/descent for the new size. Initial legacy glyph widths are provisional and cannot be published as new-size glyphs. The existing final shaper must still run, with the same exact text and nominal style flag. It actually reshapes at `oxml-layout/font.rs:3147`, replaces glyph IDs/advances/width at3207, and intentionally preserves base metrics in legacy mode at3210. Therefore updating the base shared metrics is mandatory, not only its font_size field. No second family resolution, skipped initial shaper or new reader credit is proposed.

Optional missing font/mark facts leave all provisional old values untouched. Final ordinary shaper errors remain real transactional errors, not a reason to retry the old output with reset budgets. No existing early source/font error may be replaced by a new optional proof error.

## Common-line authority and the unclosed height consumer

For an admitted script paragraph, actual nominal mark metrics provide above=mark.ascent+mark.line_gap and below=mark.descent. They can replace the script-sized line extent, with the existing nonexact spacing association applied to that actual nominal natural extent. There is no fixed82.8 anchor. The painter continues its actual line baseline minus the admitted rise at paginator.rs5890/5973. This explicitly addresses the source feedback identified in the script checkpoint, rather than changing only display size/rise.

This is a new finite nonempty-script mark authority, not global mark merging. `convert.rs:268` currently takes nonempty text extents and uses mark only for object-only lines at273. The proposed extra private helper would run only after ordinary restoration and a whole-paragraph guard, before publication. No line changes before all guards pass. Existing exact/grid/object/empty/ordinary lines keep their old API/algorithm. The equal-total body stage remains separate and rejects superscript RPr, so it must not redistribute this mark tuple again.

There is, however, a concrete public-consumer blocker. Using the full nominal mark extent with the real259/240 spacing changes line.height and paragraph height. The equal-total body-stage argument for leaving detached measurements unchanged no longer applies. `Document::measure_content` at document.rs51247 explicitly promises the same layout input, revision projection and block rules as whole-document layout. Its implementation at51306 calls the actual detached consumer. Engine::measure_content at engine.rs4267 uses layout_paragraph_with_grid at4301, so a new full-body-only stage would otherwise leave its returned height on the old script-sized path.

Existing Engine measurement arguments do not prove direct-main-body ownership. Native related_story_scope is populated only for header/footer relationships at document.rs51286. None cannot distinguish main body from all other source categories. Parsed content is a fresh standalone value, so pointer identity is not a bridge. Equality with a body paragraph is not physical role proof and could admit an equal table/note value. Do not overload related_story_scope with a sentinel or reuse the pair-permission flag for this role. No exact private cross-crate route for that necessary role is closed in this candidate under the present no-new-public-surface restriction.

Holding old height bits while assigning a larger nominal mark ascent is a different paint/line-box contract. It would need its own source-supported rule and meaningful multiline/pitch controls. It is not silently selected here to avoid measurement work. This blocker is engineering scope/caller closure, not a user preference, proof of impossibility or a waiver of the actual metric.

## Reflow, cache and minimum adoption requirements

A complete later amendment must select one coherent height/measurement policy before source edits. If full nominal-mark restoration is retained, use actual existing ParagraphReflow.paragraph_mark at block construction engine.rs13141 for every real rebreak. Initial and reflow restoration must have identical source-qualified script authority, actual mark tuple, current uniform segment facts and sizing rule. Current generic restore runs at paginator.rs5107 before real band checks. A display7 recipe cannot silently fall back to a generic script-only anchor if a later guard fails. Either source-proof/carry invariants must prove that cannot happen for this immutable finite recipe or the amendment must name a concrete transactional failure policy. No new AST shadow/history or whole-root/private Field equality is permitted.

The private body role and any dedicated source-proof scalar in existing WordParagraphPaint must participate in actual ParagraphCacheKey comparison/build at engine.rs6438/6500, not only a fingerprint. Same-owner run/mark style, nominal font, size, section/grid and permission changes need actual warm/cold/held/reopen comparison. Existing source/font/cache invalidation and P1-P7 policy lifetime remain. No new font capability cache or hidden configuration is selected. The precise retained proof shape remains to be closed with the measurement route, rather than published as an already selected API.

Decisive local controls would use existing engine/convert/font/paginator and Native measurement carriers: actual source4 semantic success before size/rise/anchor assertions, exact table-floor versus one changed unit across a half-point boundary using an existing synthetic font, nominal kern ties before scaling, inherited mark-style changes, missing mark/invalid recommendations/variable fonts, a cancelled explicit position, two real runs versus one Text, multiline wrapping, detached height versus full-body height and actual held/refused/reopen outcomes. They are unexecuted. No new native case or external font is authorized. Retain actual original K1, kern-off/modern controls, all0.5pt bounds, saved-line labels2/3/4 and failed metrics.

A later complete stage would affect existing engine/convert/block/paginator and exactly HLD03/08/12 for script/line/cache/measurement semantics, preserving the adopted pair stage's04/10 work. It cannot presently be adopted as a complete no-public-surface repair because the height/measurement and precise reflow proof contracts above are not closed. Root may investigate those concrete seams separately without changing F288 or assuming a new API lease.

## Provenance and stopping point

Source-only inspection uses the current canonical files pinned by the independently reviewed body proposal at F-X290-equal-total-body-distribution-proposal-1.md:120 through134. F290 plan remains d4fb7bed4d5261a7741777069bee05c4f3250289db7c219052ff1f914c927694. No superscript/body production amendment or new public API is adopted here. Existing0.58/0.33, nominal size11, source offsets, old failure receipts and modern positive remain intact. Source reading encountered missing guessed file paths before resolving actual owners in text.rs and oxml-core/units.rs, with no product execution or source effect.

The next action is technical closure of the actual measurement/reflow consumer boundary, not a numeric tweak, native campaign or another copy of unchanged facts. This proposal is checkpointed so F288's separately authorized formatter-only correction can proceed. It supplies no execution, source or approval permission.
