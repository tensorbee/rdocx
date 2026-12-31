# S100 Word Rust API SemVer remediation microscope pass 1

**Reviewed** the five-file working diff in `/private/tmp/rdocx-s100-word-compat`, with 398 insertions and 73 deletions against `ec0bd0f87063990f48f33a77291b72977a1398f4`. Its tracked binary diff SHA-256 at review entry and exit was `2d6645854497da959f69607a1bce7bdda19341e86c5f072d90bbffa2617dbb94`.

**Verdict** 0 defects, 0 spec or HLD mismatches, 0 smells, and 0 nitpicks for the scoped remediation.

## Published shapes and projection

I independently compared the ordered field declarations of `CT_OuterShadow`, `CT_Shape`, and `CT_Inline` to the locally cached published `rdocx-oxml` 0.19.0 source. All three match, including the field types and visibility. The added picture line and affine shadow data now comes from retained picture properties. The SmartArt layout relationship is projected from the selected inline source. The authored public picture options, Word serialization, and physical relationship ownership remain as approved. `crates/rdocx-oxml/src/drawing.rs:737`, `crates/rdocx-oxml/src/drawing.rs:822`, `crates/rdocx-oxml/src/drawing.rs:5250`, `crates/rdocx-layout/src/engine.rs:23347`, and `.claude/plans/F-297-design.md:19`

## Namespace and physical source

Direct inline drawings recover their scope from the existing run namespace records. Anchored pictures use the bindings retained for their own drawing. For an alternate inline object, the layout uses the same flagged raw wrapper ordinal, reconstructs the retained wrapper scope, and requires that the selected inline bytes match before using its bindings. This preserves qualified branch aliases and shadows while leaving ordinary and alternate raw emission intact. SmartArt still qualifies the layout ID within the physical media owner and retains the existing paragraph and cached diagram prerequisites. The parser and native controls distinguish the foreign effect and relationship names, source aliases, selected and unsupported alternate branches, and direct from anchored paint. `crates/rdocx-oxml/src/text.rs:21410`, `crates/rdocx-oxml/src/text.rs:22100`, `crates/rdocx-oxml/src/drawing.rs:4324`, `crates/rdocx-oxml/src/drawing.rs:5286`, `crates/rdocx-layout/src/engine.rs:23593`, and `.claude/plans/F-303-design.md:75`

## Verification

The two exact default and all-features compatibility checks against published 0.19.0 passed. The scoped OOXML suite passed 46 cases. I independently ran the retained executable for the exact namespace case, native styled picture paint, and owner-specific SmartArt advance. All three passed. The neighboring anchor, composed layout, and diagram checks, scoped strict Clippy, and WASM target check also passed in their retained logs. The combined sprint verification remains separate. `/private/tmp/rdocx-s100-word-compat-semver-final-default.log`, `/private/tmp/rdocx-s100-word-compat-semver-final-all.log`, `/private/tmp/rdocx-s100-word-compat-oxml-tests.log`, and `/private/tmp/rdocx-s100-word-compat-neighbor-controls.log`
