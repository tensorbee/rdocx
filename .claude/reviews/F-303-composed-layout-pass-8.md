# F-303 composed Word layout microscope pass 8

**Reviewed** the focused H1 remediation, four tracked files with 288 insertions and one deletion against `17649fe718961a30e597f4fdcc8f33d7f1dd393b`. The tracked binary diff SHA-256 at entry and exit was `5c96e4cb3f0bdf90b1b3f13eb910f632aa0bf98add118daada9b74ddd0b55447`.

**Verdict** 0 defects, 0 spec or HLD mismatches, 0 smells, and 0 nitpicks in this localized pass. The combined native Word layout gate remains open.

## Pass 7 finding

H1 is closed. The paginator test supplies a registered Figure ID and a single shared image payload to the full `render_shape_text` path. It requires that exact ID in the resulting wrapper, resolves its alternate text, and verifies shared image bytes, media identity and content type. The move combines a nonzero frame offset and insets and compares the resulting rectangle to the exact single translation. This control fails if the wrapper is removed, the ID is cleared or replaced, or the image moves twice. `crates/rdocx-layout/src/paginator.rs:18044`, `crates/rdocx-layout/src/paginator.rs:18108`, and `crates/rdocx-layout/src/paginator.rs:18138`

The authored DOCX case separately requires the source description, the image's actual marked wrapper and its unset PDF structure ID in both inset modes. It verifies unchanged serialized bytes across layout. The HLD now describes this existing authored projection and limits the Word raster claim to geometry. The earlier nested PDF structure gap is explicit and remains outside this focused translation. `crates/rdocx/tests/regression_test.rs:443425`, `crates/rdocx/tests/regression_test.rs:443491`, `docs/hld/08-rendering-spec.md:5235`, and `docs/hld/12-testing-strategy.md:6376`

## Verification and scope

The production translation hunk is unchanged from Pass 7, so the exact default and explicit-zero native Word raster observations still apply to this repair. The assigned-ID paginator test and the authored nested-image regression passed. Scoped strict Clippy completed. The retained native replay material supports the current review. `crates/rdocx-layout/src/paginator.rs:10158`, `/private/tmp/rdocx-s100-f303-evidence/textbox-marked-inset-tagged.log:32`, `/private/tmp/rdocx-s100-f303-evidence/textbox-marked-inset-h1.log:11`, and `/private/tmp/rdocx-s100-f303-evidence/textbox-marked-inset-h1-clippy.log:3`

## Final acceptance

The localized nested-image placement and existing wrapper behavior are verified. The nested chart and combined whole-page Word comparison remain open under A2 and final integrated A-B1. Internal measurements are omitted. `.claude/plans/F-303-design.md:79`
