# F-X243, all aspects, pass 2

**Reviewed**: `work/f-x243-codex` working diff at Base `027453971`, seven tracked files with 2105 insertions and 56 deletions. The independently checked binary diff SHA-256 is `eb5cde4983fa0a61868a2dfd353f7f0f42aa9ae981f8c9ee3a5c29bf2c45d67c`.
**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D1, an empty inline widget still loses its middle position in tagged reading order

`crates/rdocx-layout/src/engine.rs:41555`, `crates/oxml-pdf/src/writer.rs:848`, `crates/oxml-pdf/src/writer.rs:870`, `crates/oxml-pdf/src/writer.rs:884`, `crates/oxml-pdf/src/structure.rs:93`, `crates/oxml-pdf/src/structure.rs:312`, `.claude/plans/F-X243-design.md:39`

The new splitter fixes the first D1 case. The actual removed value leaf provides a structure owner and a leaf-order cut. The marked-content runs then appear on either side of the Form. A truly empty inline field from F-X242 supplies a placed caret and no value leaves. On a page with only that widget, the filtering loop skips the page. Even on a page with other attributed widgets, the cut collector runs before geometrical fallback and only sees owners of removed leaves. For an empty widget placed between two static text runs on the same baseline in one marked paragraph, the current fallback compares only y. It chooses the first run, the structure fallback assigns the paragraph, and its Form precedes the undivided MCR holding both neighbors. Reading order remains wrong. Extend the existing tagged test with an empty value, no selected leaves and a caret between the two surviving text runs. Require ordered before MCR, widget Form and after MCR, with both static runs preserved and the parent-tree references intact. `crates/oxml-pdf/src/writer.rs:3928`, `crates/oxml-pdf/src/writer.rs:4008`.

## Smells

None.

## Nitpicks

None.

## Resolved and evidence checked

- The nonempty D1 fixture now checks distinct before and after MCRs, shared paragraph parent-tree entries, the intervening Form, and removal of only the value leaf. The grouped fixture checks one translation. The splitter keeps the same graphics group while relocating the marks to its surviving child ranges, so the existing transform, opacity and clip remain on the group. `crates/oxml-pdf/src/writer.rs:1143`, `crates/oxml-pdf/src/writer.rs:1216`, `crates/oxml-pdf/src/writer.rs:2944`, `crates/oxml-pdf/src/writer.rs:4042`.
- D2 is resolved. Preflight checks both endpoint coordinates and dimensions in the same f32 arithmetic used by the normal and checkbox appearance boxes. A valid extent bounds the checkbox stroke and fractional points. The width and height overflow cases separately check field-specific refusal before output. `crates/oxml-pdf/src/writer.rs:695`, `crates/oxml-pdf/src/writer.rs:1333`, `crates/oxml-pdf/src/writer.rs:3690`.
- D3 is resolved. The same normalized optional tooltip drives field TU and tagged Form Alt. The tagged fixture exercises meaningful, absent and whitespace-only input, and the latter two omit TU. `crates/oxml-pdf/src/writer.rs:835`, `crates/oxml-pdf/src/writer.rs:954`, `crates/oxml-pdf/src/writer.rs:975`, `crates/oxml-pdf/src/writer.rs:4098`, `crates/oxml-pdf/src/writer.rs:4129`.
- The frozen receipt records genuine pre-repair failures for the three original discriminators, all four current scoped tests passing and the existing ordinary byte pin passing. The residual empty-field input derives from source review and has no claimed test execution. Final pypdf, veraPDF, Word and viewer qualification, Unicode edit/save/reopen, hash and pixel, WASM and packaging remain pending. `.claude/scratch/F-X243-progress.md:48`.

## Not found

No additional geometry, tooltip, ordinary-route, panic, OOXML or hygiene findings. The untracked review file, ignored sprint receipt and isolated Cargo target support active sprint work. No build or external oracle ran during this review.
