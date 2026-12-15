# F-X405, corrective shared Body provider, all aspects, pass 4

Reviewed the frozen sprint working diff against c4b0a4262. The 28 product and HLD files contain 15529 insertions and 3291 deletions. The scope is the shared Body provider needed by F-X362.

**Verdict** 3 defects, 0 smells, 0 nitpicks.

## Defects

### D2, repeat import still bypasses the parent for selected comments and notes

The top-level Bytes importer now receives the real parent. Its comment dependency writer at `crates/rdocx/src/comments.rs:1230` still calls the ordinary serializer. The repeat reaches it at `crates/rdocx/src/field.rs:6778` and through recursive discovery at `crates/rdocx/src/field.rs:13982`. The individual selected comment writers at `crates/rdocx/src/field.rs:7767` and `crates/rdocx/src/field.rs:8290` also bypass the parent. The subsequent read at `crates/rdocx/src/field.rs:7782` cannot charge for the previous writer's work. The approved six-call comment dependency handoff appears at `.claude/plans/F-X405-design.md:12653`.

The same invariant fails on a selected note. Recursive dependency discovery uses the ordinary note getter at `crates/rdocx/src/field.rs:13972`. Its fallback closes the selected owner with an independent producer at `crates/rdocx/src/document.rs:49917`. A cache miss in selected dependency enumeration parses the whole physical note part without the supplied capture at `crates/rdocx/src/field.rs:13832`.

Exercise a repeated item that selects a comment with retained namespaced content and a footnote whose child relies on an ancestor binding. Compare exact remaining allowance at the individual producers and on a repeated visit. Include Bytes, Source with a declined companion, and a healthy control. A matched final XML document alone cannot detect the extra allowance.

### D5, two actual repeat identity wrappers bypass the funded lower producer

The source companion path at `crates/rdocx/src/field.rs:13542` calls ordinary source composition with a generated prefix-binding literal. The new lower operation at `crates/rdocx-oxml/src/document.rs:9512` performs the real Source admission and charges the namespace declaration before materializing output. The Native path never invokes it. The equivalent-leaf header/footer check at `crates/rdocx/src/field.rs:12094` similarly constructs an unfunded wrapper when the template renames bookmarks. Its callers include the selected relationship importer at `crates/rdocx/src/field.rs:11925`. Both producer paths are required in the helper matrix at `.claude/plans/F-X405-design.md:12629`.

Use a selected Source companion with no identity patch and a leaf header with a renamed bookmark reference. Each path emits a real namespace-bearing wrapper even when its following scan produces no edits. Verify that a short Body allowance leaves the refusal observable by the caller and that an earlier Source admission error retains priority.

### D6, related-story publication has unfunded writer fallbacks

The additive footnote flush enters `serialized_footnote_fragment` at `crates/rdocx/src/document.rs:39902` when a new note has no reusable Source. The ordinary helper serializes the note at `crates/rdocx/src/document.rs:22355` and closes its namespaces at `crates/rdocx/src/document.rs:22364`. Neither gets the surrounding capture. A second path closes authored drawings before the funded whole-footnotes or comments writer at `crates/rdocx/src/document.rs:39958` and `crates/rdocx/src/document.rs:40014`. Its actual inline and anchor closers at `crates/rdocx/src/document.rs:32737` and `crates/rdocx/src/document.rs:32747` discard the parent.

Use a repeat that appends a note to a part with preserved producer XML, and a final publication with an authored drawing requiring a prefix insertion. An otherwise sufficient budget that excludes the fallback's new declaration currently permits extra work. Test both entry cases with an adjacent ordinary save control.

## Prior findings and gates

Pass 3 D1's initial inventory, note identities and formatter snapshot now pass the operation's actual handle. The cache fix at `crates/rdocx/src/document.rs:10022` avoids installing a failed operation's result. The cold-cache retry regression and warm inventory regression at `crates/rdocx/src/document.rs:90984` and `crates/rdocx/src/document.rs:90903` cover the old D3 failure. The Bytes closure threshold at `crates/rdocx/src/document.rs:90858` demonstrates the first namespace closure addressed under D2. The remaining D2 paths above are separate later producers.

The recorded 79 focused tests passed. They include ordinary chart save, callback, Source and Bytes controls and the new cache and declaration regressions. Baseline Poppler evidence used the pinned tool. Full verification and the final integrated review are separate gates.

## Other aspects

Correctness, contract and test coverage yielded the findings above. No additional panic, structural or OOXML child-order finding was identified in the traced paths. The superseded setter script and generated samples cited in pass 3 are gone. Remaining qualification logs and the original comparison executable still support active sprint work. No further hygiene finding. Zero smells and zero nitpicks.
