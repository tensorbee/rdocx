# F290 script and body-line source checkpoint

This is a paused source-only investigation, not an approval or completed mechanism review. Root requested the checkpoint before separate F288 author remediation. No product import, build, test, font tool, PDF extraction, native action or additional source variant ran in this investigation. Only retained evidence and actual source were read. Superscript and saved-body-line production rules remain unclosed.

## Applicable contract

The canonical F290 plan SHA256 is `d4fb7bed4d5261a7741777069bee05c4f3250289db7c219052ff1f914c927694`. Root adopted the finite additive pair-permission P1-P7 stage in `a9c90e8a`, followed by EOF-only correction `c8725878`. That stage is selected, with no source claim/compiler lease granted here. The earlier retained report's historical statement that no transport/API was selected is superseded for this stage. Original A1-A7 remain. The explicit outstanding superscript/body-line boundary is `.claude/plans/F-X290-design.md:417` and `:419`.

## Additional source closure: script size, rise and common line baseline are separate

Current superscript handling scales nominal size by0.58 and raises by0.33 of nominal size at `crates/rdocx-layout/src/engine.rs:12015`. The actual font lookup and metrics then use that scaled size at `:12038`. Ordinary Word line restoration obtains metrics using `segment.font_size` at `crates/rdocx-layout/src/convert.rs:327`. For a nonempty text line it installs those extents at `:268`, without merging the paragraph-mark extent used only in the object-only branch at `:273`. Painting computes the common line baseline at `crates/rdocx-layout/src/paginator.rs:5890` and subtracts the script baseline offset at `:5973`.

For the retained nominal11pt Carlito superscript, this actual path explains the library result without a fitted value: display6.38pt, common baseline72+1950/2048*6.38=78.07470703125pt, rise3.63pt, hence glyph baseline74.44470703125pt. Carlito's actual selected Win ascent1950, descent550 and zero external leading are retained in `rendering/saved-line-static-closure-1/REPORT.md:9`. The current per-face selection is `crates/oxml-layout/src/font.rs:778`, with unsigned Win selection at `:813` and leading at `:818`.

The actual retained native observations are glyph baseline77.76pt, display6.96pt and separate paragraph-endmark baseline82.8pt in both kern-off and enabled controls. See `.claude/scratch/S96.1-design-inputs/rendering/native-fact-successor-1/REPORT.md:29`. The native endmark is Calibri, whereas the script is physically joined Carlito. Its observed baseline is an observation, not proof of a universal mark-max rule.

Thus the native-minus-library common-anchor difference is4.72529296875pt, while the rise difference is1.41pt, leaving glyph-baseline difference3.31529296875pt. The retained equal script-font descender ratio250/1000 and display-size difference0.58pt add0.145pt to the lower-edge term, yielding3.46029296875pt. This decomposes the already recorded3.46029pt failure. It adds no new measurement or acceptance. A size/rise-only substitution into the present pipeline also changes common line extents. A closed repair must explain that feedback, not silently hold the anchor fixed.

The actual OS/2 script recommendations and their coincidentally matching0.24pt projection remain a hypothesis at the retained report `:31`. No Word rule, rounding grid, global font ratio or mark authority is selected here.

## Body-line stopping point

The saved-source join and current baselines are preserved in `.claude/scratch/S96.1-design-inputs/rendering/line-source-terms-1/REPORT.md:7` through `:25`. Current first baseline58.8515625pt and repeated41.935546875pt advance do not reproduce native59.28pt and42/41.76pt advances. A fixed-total hhea-plus-leading redistribution and an ascent-only change are different counterfactuals with different downstream line spacing. Neither closes the native producer law. Actual body/label coupling is recorded at `:33`, so a label-only nudge is not an appropriate owner repair.

The separate exact-frame facts do not select a nonexact Carlito body-line rule. `.claude/scratch/S96.1-design-inputs/rendering/cross-face-source-terms-1/REPORT.md` preserves that caller distinction. No additional font input, native campaign, tolerance change or offset substitution follows from this checkpoint.

## Provenance and limits

Paths prefixed `rendering/` above resolve under `.claude/scratch/S96.1-design-inputs/`. The retained `native-fact-successor-1/RAW_NATIVE_LIBRARY_FACTS.json` SHA256 is `39ecc2782dac8a2481ced57795c5721b899243a4a9f4ff95a4184f482a016ed5`. Its two script sources are `8b08469a725be2a07dc701f618a5d73633c90979e30acceca77eb13d23c7b3fc` and `3df0eda61ba0248ebdb97a291422ed93fd5a987be83593c1fecb7e621950d15a`. Physical Carlito-Regular SHA256 is `b4ff23ba370cc95a3c349336b73f9c28514a1371210f89832efc85c4b1ea7131`. Saved-line source SHA256 is `49931a43f65cfd6510d3fe360d2498b9574b003246a06d638842f342ae372b47`. Those are retained producer observations, not new executions on this revision.

No new defect/smell/nit classification or production amendment is asserted by this incomplete investigation. The concrete unresolved mechanism is the joint nominal/script/line-baseline authority and Word's saved ordinary-line metric distribution/export placement. Original failed metrics and0.5pt bounds remain. F288 author remediation now proceeds separately, without changing these source facts.
