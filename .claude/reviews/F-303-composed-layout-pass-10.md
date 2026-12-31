# F-303 composed Word layout microscope pass 10

**Reviewed** the localized watermark remediation across four tracked files with 301 insertions and two deletions against `abc5241117daf52f43312d329b8fcad2693512c4`. The tracked binary diff SHA-256 at entry and exit was `9c32c467f82b13d9114acfa98abff6843c1dc17f1f1a8b80c58ce422f1f1faca`.

**Verdict** 0 defects, 0 spec or HLD mismatches, 0 smells, and 0 nitpicks in this localized pass. The combined native Word layout gate remains open.

## Pass 9 finding

D1 is closed. The qualifier requires one instance of each qualified node from Choice through the anchor, graphic, graphic data, shape, body properties, and plain warp. It separately requires a single direct WPS text-box owner and a single qualified text story within that owner. A second graphics or text-box path fails before the projector can overwrite the accepted shape's text. The exception remains confined to the authored run-level WPS and Word2018 choice. `crates/rdocx-oxml/src/drawing.rs:1754`, `crates/rdocx-oxml/src/drawing.rs:1790`, `crates/rdocx-oxml/src/drawing.rs:1812`, `crates/rdocx-oxml/src/drawing.rs:1834`, and `crates/rdocx-oxml/src/drawing.rs:1883`

The RED log records the prior code admitting an extra qualified text box. The frozen test now supplies distinct second text box, shape, graphic data, and graphic siblings without a second warp. Each case requires an inactive modern projection, exactly one fallback paint with the expected text and opacity, and exact physical header bytes on save. Encoded namespace and original paired paint controls remain positive. The separate modern-only case reopens one anchored projection in the first header and preserves the default header bytes. `crates/rdocx/tests/regression_test.rs:406970`, `crates/rdocx/tests/regression_test.rs:407010`, `crates/rdocx/tests/regression_test.rs:407049`, `crates/rdocx/tests/regression_test.rs:444596`, and `/private/tmp/rdocx-s100-f303-evidence/watermark-w16-sibling-red.log:17`

## Verification and scope

I independently ran the retained exact test executable for the watermark and physical owner cases. The watermark case requires the existing sprint test stack setting for this direct debug invocation. Both cases passed with the applicable setup. The final F-X314 attribute round-trip log passed. Scoped Clippy and the WASM target check passed. The expected review files and active logs support this gate. `/private/tmp/rdocx-s100-f303-evidence/watermark-w16-pass10-fx201.log:15`, `/private/tmp/rdocx-s100-f303-evidence/watermark-w16-pass10-final-compat.log:11`, and `/private/tmp/rdocx-s100-f303-evidence/watermark-w16-pass10-final-fx314.log:6`

## Final acceptance

The localized watermark controls do not qualify the separate combined whole-page Word comparison under A2 and final integrated A-B1. Internal measurements are omitted. `.claude/plans/F-303-design.md:79`
