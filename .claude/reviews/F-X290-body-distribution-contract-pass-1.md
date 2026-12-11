# F-X290, body-distribution contract, pass1

**Reviewed**: the complete134-line Cell-authored equal-total body-line proposal, canonical F290 contract, current producer/cache/reflow/font callers, locked primary parser implementation and retained line/cross-face facts. This reviewer did not author the proposal. This is a source-only contract review, not an implementation microscope or feature claim.

**Verdict**: 0 contract defects, 0 smells, 0 nitpicks. No product or plan change, build, test, import, renderer, extraction, native action or oracle ran. Only this review file is written. F288's separate source/controller/inputs/HLD freeze remains untouched.

## Defects

Zero.

## Smells

Zero.

## Nitpicks

Zero.

## Assessed without additional findings

### Callable source role, cache and ordinary fallback

The real main-body traversal has actual section geometry before its call at `crates/rdocx-layout/src/engine.rs:4757` and `:4774`. The private body helper at`:6381` has both uncached and retained-cache construction paths at`:6407` and`:6470`. Actual key comparison at`:6438` and construction at`:6500` are concrete insertion points for the proposed body-role permission. Paragraph fingerprint alone is not the proposed authority. The proposal explicitly requires comparison and construction to carry the same permission at `.claude/reviews/F-X290-equal-total-body-distribution-proposal-1.md:70` and`:76`.

The existing source-and-direction wrapper at engine.rs11273 and substantive table-aware producer at11347 can accept private context without changing public `layout_paragraph` at11183. Notes at notes.rs221, table cells at table.rs1739, furniture at engine.rs15471, text boxes and detached/low-level consumers have explicit old-policy routes. The new rule is confined to demonstrated horizontal ordinary body flow. It does not infer that role from SourceNodeId, a label or a model identity. No missing public operation or new forwarding-only abstraction is required.

### Resolved RPr, whole paragraph and reflow proof

The proposal's source gate requires absent effective vert_align and position on text and paragraph-mark RPr at proposal`:62`. That is stronger than a zero net paint shift. Actual run cascade/direct merge occurs at engine.rs11929 and the paragraph-mark cascade/direct merge at`:12826`. Both script and position arithmetic are performed later at`:12015` and`:12032`. The proposed private paint permission must represent this admitted source domain, including those resolved-source exclusions, before it is carried to reflow. It cannot be merely a body-location bit while ignoring the expressly required RPr test.

The whole-paragraph uniform actual FontId/positive-size envelope at proposal`:60` closes the independent maximum-ascent/maximum-descent issue in current `convert.rs:240`. Empty, structural, mixed-size/face, marker, field, note, link, object, border and offset states decline entirely. The after-collection guard at proposal`:74` has a concrete location after real restored lines, private annotation binding and actual anchor collection at engine.rs13085 through13135. It cannot publish a positive from early incomplete input.

Reflow currently restores Word metrics at paginator.rs5107 before subsequent band checks. Proposal`:78` requires rerunning the complete current line/face envelope there, using only its source-qualified immutable paint permission. The proposed bool does not certify later shaped output. Source RPr proof remains tied to the actual admitted producer, while changed lines/faces/sizes/objects are rechecked. Full band, source, refusal and publication checks remain. No per-line partial write or synthetic flag-only lifecycle proof is permitted by this contract.

### Integer units and preserved pitch bits

The physical source is callable today: `FontManager::font_data` at `crates/oxml-layout/src/font.rs:3521` returns actual immutable bytes, collection index, selected variations and synthesis flags exposed in `output.rs:552`. It does not choose another family. Temporary Arc/family/variation cloning is real cost, disclosed at proposal`:43`, without a new retained font proof/cache.

Current `word_line_metrics` at font.rs2619 scales by size divided by the loaded face's unitsPerEm. The proposed unit-size call, actual matching unitsPerEm, finite/integral/range checks and checked integer sums at proposal`:51` through`:52` can therefore obtain and compare the existing policy without copying its Windows formula. Selected variations/synthesis and unknown domains decline. The raw hhea fields use signed16-bit storage, converted to checked i32 values before positive descent and sums. No signed negation or sum needs to occur in narrow storage.

Equal source-unit totals alone do not promise identical floating line-height bits. The proposal explicitly keeps existing line.height and line_gap unchanged at`:66`. Current restoration computes the old height, including its minimum-height/spacing/grid policy, at `convert.rs:188` through`:213`. The new helper must first validate the whole eligible paragraph and usable old extents, then update only ascent/descent. A later failed guard cannot leave an earlier line redistributed because proposal`:60` forbids partial selection and`:64` requires validation before the change. This is implementable as guard-before-write traversal with one uniform face/size, not an epsilon or reassociated float-sum proof.

### Parser acceptance is not optional metadata proof

Inspected actual locked ttf-parser0.25.1, selected in `Cargo.lock:2306`. Its hhea reader at the local dependency `src/tables/hhea.rs:21` requires at least36 bytes but skips the version at`:29`. Successful typed Face/table parsing alone therefore does not establish supported hhea-version metadata. Proposal`:50` requires unknown/malformed values to retain old routing, and its helper has actual raw FontData bytes for bounded checking. That unknown fallback remains an implementation obligation. This review gives no permission to treat ignored header/version facts as positively validated.

The same dependency's OS/2 parse at `src/tables/os2.rs:372` admits versions0 through5 with version-specific minimum lengths. Version0 has no defined codepage-range representation even if extra padding bytes exist. It cannot satisfy proposal`:48` by pretending absence is non-CJK. Unsupported, incomplete or otherwise unclosed codepage/selection/version facts must decline the optional rule, preserving existing old behavior and errors. Actual CJK and USE_TYPO_METRICS routing remains with current `WordLineUnits::of` at font.rs778. Invalid CJK facts cannot be reclassified through a negative typed result. This is conservative optional proof, not a claim of a new Word compatibility law or broader parser rejection.

### Public metrics, labels, ownership and error order

The public shared metrics and existing Word tuple API remain unchanged at font.rs2593 and2619. The current Carlito1950/550/0 test at`:4311` remains authoritative for that API. The proposal introduces a separate conditional body distribution, not a silent replacement of those tuples or a shared/PPT change. Exact, rotated, frame, table, note, low-level and unknown contexts remain old behavior. This also respects the retained cross-face finding that exact-frame baseline authority differs from ordinary auto-line distribution.

Body and generated line-number labels still consume the same actual ordinary line baseline at paginator.rs3275 and5890. No label-only coordinate, nominal size, descriptor or font substitution is introduced. Detached measurement exposes height/diagnostics rather than a baseline, and its old route has a meaningful unchanged-height comparison obligation at proposal`:88`.

Optional font/Face work occurs after existing source/font/anchor preparation, returns unavailable rather than a new product error and must not replace mandatory Source readers or their first errors. Old restored lines remain unchanged on failed qualification. Existing immutable held results, actual cache key/source freshness and staged refusal/publication boundaries remain. Inline key/paint accounting changes, temporary clone/parse cost and final composed memory/performance proof are explicit debt, not waived by this design.

## Evidence authentication and remaining acceptance

Proposal SHA256 is `2e20d15e8adfe531bf0543ec3b41da1a19a3ed388bf4a31a49eac14ebbcc256b`. Independently authenticated all15 declared source/evidence pins at proposal`:120` through`:134` against current canonical files, including F290 plan `d4fb7bed4d5261a7741777069bee05c4f3250289db7c219052ff1f914c927694`. Review HEAD is `0269ab4134d61a1edf430090e3aa51f5956d0de8`. These are source/evidence identities, not a product build or execution receipt.

The local locked primary parser files are under `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/ttf-parser-0.25.1/`. Their SHA256 values are hhea.rs `368261d1cb1c869f1f5177cb72b83a6bc7b8c1e093cf2d57cbab53a8a5e7a663` and os2.rs `24d39455fdf53e4c85510f87446e4f6dca834b0bd6a82cfdf052fe7b1d4869f0`. No third-party behavioral inference or new Word observation is substituted for their actual source.

Retained line-source-terms REPORT.md:15 through25 distinguishes fixed-total redistribution from ascent-only pitch changes and preserves native42/41.76 advances and the actual0.511225pt failure. Its`:37` preserves the different11pt residual. The candidate remains an intended falsifiable distribution, not recovery of Word's unique metric/export algorithm. The source rule is testable without accepting that law as fact.

The decisive controls at proposal`:94` through`:100` require successful old-source operations, meaningful actual RED/GREEN, complete height bits/pitch/text/pages, real static-face activation, malformed/unsupported/domain old-output controls and actual same-owner/reflow/reopen/public behavior. These are future obligations. No case, native failure or tolerance is reduced. Superscript, half-point projection, quantization/grid and the unexplained native baseline increments remain unclosed and unselected. The adopted P1-P7 pair stage stays distinct.

The proposed additional HLD03/08/12 list preserves the already adopted full stage's04/10 obligations. Root must separately adopt this body stage and schedule implementation. Actual implementation/scoped artifact-bound proof and independent review, original five K1/saved-line0.5pt acceptance, fonts/native/source/schema/public/typing/package/hash/pixel/resource/memory/performance and final sprint union remain due. F288's eventual source integration requires real revalidation. Neither current canonical pins nor this review qualify its unintegrated worker changes.
