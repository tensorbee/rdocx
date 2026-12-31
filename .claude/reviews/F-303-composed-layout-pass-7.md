# F-303 composed Word layout microscope pass 7

**Reviewed** the focused nested image remediation in four tracked files with 175 insertions and one deletion against `17649fe718961a30e597f4fdcc8f33d7f1dd393b`. The tracked binary diff SHA-256 at entry and exit was `7cd71f1b46f9dd4a70682b3fc08b6813ff47416e311689f3712ece20fbdb8818`.

**Verdict** 0 geometry or product defects in the focused translation, 1 HLD and evidence mismatch, 0 smells, and 0 nitpicks. The combined native Word layout gate remains open.

## Spec and HLD mismatches

### H1. The nested PNG control does not establish preservation of a registered Figure identity

`docs/hld/08-rendering-spec.md:5235`, `docs/hld/12-testing-strategy.md:6376`, `crates/rdocx/tests/regression_test.rs:443469`, `crates/rdocx/tests/regression_test.rs:443503`, and `.claude/plans/F-303-design.md:79`

The test requires a marked wrapper but only verifies its Figure and alternate text if it contains a structure ID. Comparing the optional IDs across inset modes accepts two absent IDs. I inspected the exact authored DOCX and confirmed its nested `NestedMark` image has the description `Text box inset`. Independent PDF structure extraction on both the previous and reviewed product exports found the unrelated group Figure but no Figure for that nested image. The source description and marked wrapper are therefore distinct evidence from a registered PDF Figure for this route. The absence predates the translation change.

The translation preserves the wrapper and its existing structure value by mutating only its image rectangle. To substantiate the preservation claim, add a discriminating control with an assigned Figure ID at the coordinate-translation boundary and verify the ID survives. In the authored nested case, explicitly test the existing wrapper state and retained source description, and keep the nested PDF projection gap visible when accounting for A1. The Word raster controls establish geometry only.

## Other paths examined

- The shallow translation reaches a single direct image inside the mark precisely once. The wrapper stays in place. Ordinary paint still goes through the existing shallow path, grouped figures remain under their existing transform path, and the anchored objects are composed later using their own geometry. The change is local to shape text rendering. `crates/rdocx-layout/src/paginator.rs:9931`, `crates/rdocx-layout/src/paginator.rs:10156`, `crates/rdocx-layout/src/paginator.rs:10171`, and `crates/rdocx-layout/src/paginator.rs:14147`
- The scoped RED fails the nonzero-origin assertion before the fix. GREEN covers default and explicit-zero insets, physical dimensions, unchanged body image placement, and unchanged serialized package bytes. I independently rasterized the retained direct Word and candidate PDF pairs using pinned Poppler. The candidate matched the nested image boxes in both pairs. The earlier default and zero placements coincided, and the candidate preserved explicit-zero geometry while moving the default picture. The scoped neighboring and composed checks, Clippy, and WASM check passed. `crates/rdocx/tests/regression_test.rs:443496`, `/private/tmp/rdocx-s100-f303-evidence/textbox-marked-inset-red.log:19`, and `/private/tmp/rdocx-s100-f303-evidence/textbox-marked-inset-native.log:9`
- The numbered review, retained exact PDFs and replay probe support the active acceptance checks. The new test writes no files.

## Final acceptance

The localized native PNG geometry control passes. The separate nested-chart and whole-page Word acceptance remain open under A2 and final integrated A-B1. Internal measurements are omitted. `.claude/plans/F-303-design.md:79`
