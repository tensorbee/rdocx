# F-303 composed Word layout microscope pass 9

**Reviewed** the Word2018 watermark compatibility remediation across four tracked files with 253 insertions and two deletions against `abc5241117daf52f43312d329b8fcad2693512c4`. The tracked binary diff SHA-256 at entry and exit was `e72defd0af8c93b6460ac73b5b7ea610d2f06432894530b281251820a69845b2`.

**Verdict** 1 defect, 0 independent spec or HLD mismatches, 0 smells, and 0 nitpicks. The combined native Word layout gate remains open.

## Defects

### D1. A second qualified payload can borrow the first watermark's warp

`crates/rdocx-oxml/src/drawing.rs:1807`, `crates/rdocx-oxml/src/drawing.rs:1853`, `crates/rdocx-oxml/src/drawing.rs:4825`, and `crates/rdocx-oxml/src/drawing.rs:4859`

Qualification counts the drawing, anchor, document properties marker, and the plain warp. It accepts repeated qualified graphics, graphic data, and shape nodes. An admitted choice can contain its original complete watermark and a second qualified `wps:wsp` with a text box and no warp. The original satisfies the warp flag. The subsequent shape is still inside the accepted namespace set and does not trip the second-warp guard. The normal anchor parser enters the sibling's WPS scope and replaces the same projected text body with the sibling text. The first shape's body properties remain selected. The same situation can be expressed with a second `a:graphic` or `a:graphicData` carrying the extra shape.

The new exception is intended for one qualified authored watermark. Count or otherwise close the payload chain before projection and retain the fallback when that chain is ambiguous. Add cases with another qualified graphics or shape owner carrying text and no second warp. Check exclusive fallback paint and unchanged source. This finding follows from the validator and projector on the frozen source. Its additional sibling variant was not separately rendered in this pass.

## Other paths examined

- The exact live WPS and Word2018 capability pair is required for the new path. An encoded equivalent binding projects modern paint. A shadowed capability, wrong primary owner, or unsupported Word2018 payload leaves the fallback available. Existing supported choices continue through the ordinary selector. The paired test checks exclusive paint and retained physical source. `crates/rdocx-oxml/src/drawing.rs:1415`, `crates/rdocx-oxml/src/drawing.rs:1672`, and `crates/rdocx/tests/regression_test.rs:406940`
- The authored modern-only first header reopens with exactly one anchored projection while the default physical header remains byte-identical. The separate existing source qualification for watermark replacement remains outside this render selector. The frozen watermark behavior, physical ownership, attribute round-trip, scoped strict Clippy, and WASM checks passed in the retained logs. The earlier watermark log captures the original fallback selection regression. `crates/rdocx/tests/regression_test.rs:444580`, `crates/rdocx/src/document.rs:1819`, and `/private/tmp/rdocx-s100-f303-evidence/watermark-w16-reviewed-fx201.log:14`
- The worktree contained the expected four tracked changes. The test and ownership logs serve the current gate.

## Final acceptance

This review addresses the watermark compatibility remediation. The separate combined whole-page Word result remains open under A2 and final integrated A-B1. Internal measurements are omitted. `.claude/plans/F-303-design.md:79`
