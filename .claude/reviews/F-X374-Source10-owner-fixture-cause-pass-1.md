# F-X374, Source10 owner fixture cause, pass 1

**Reviewed**: Actual Source10 ordinary test first failure and the existing source rules for this exact fresh-picture fixture.
**Verdict**: 1 defect, 0 smells, 0 nitpicks. Q-S961-INT-1855 is the premature projected-item cardinality premise. No shipping stale-owner cause is established.

## Actual observation and custody

Authenticated execution MANIFEST `65d68647ede4cfcc4e6d8edc000c84d2b5eac7c8312cd0a3caa96d51b7b9c165`,37 members, and all36 textual receipt/log members. The binary payload was deliberately excluded without reading or executing it. No target or executable was accessed. Raw BODY stdout/stderr, child END and Root owner wait agree: actual96710wait1, fresh Native LIB0, sole positive catalogue0, BODY101, zero ignored. The failure is items.len at worker document.rs61732, actual3 versus expected1. Root has released the compiler lane. Clone/preparation, strict owner lookup and every later assertion were unvisited.

This assessment reads the unchanged Source10 ordinary source and original regression. N denotes `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x374-codex/crates/rdocx/src/document.rs`. D denotes that worker's `crates/rdocx-oxml/src/document.rs`. R denotes its existing `crates/rdocx/tests/regression_test.rs`. The earlier static clean Source10 review did not identify this premise defect. The new actual failure and traced rules supersede that aspect without rewriting the ended report.

## Defects

### Q-S961-INT-1855, story projection is not the count of direct fragment blocks

`crates/rdocx/src/document.rs:61732`

The test assumes adding one picture paragraph makes story_items return exactly one item. story_items is a supported-content projection, including selected nested objects and preserved direct nodes. It is not the direct fragment-block list. The exact three entries follow independently from current source:

1. Paragraph. Document::new delegates to the Word-compatible profile at N29665 and constructs CT_Document::new at N29673. D17511 creates CT_Body::new, whose content is initially empty at D16770-16774. try_add_picture constructs one inline drawing, one Drawing run and one paragraph, then pushes exactly that paragraph at N46406-46447. There is no extra default paragraph. The direct paragraph is classified at N21483-21491 and emitted to the projection by the start/end scanner path N23165 and N23320-23333.
2. Drawing. The same paragraph contains a real w:drawing. The scanner explicitly lists nested Word drawing/pict when outside another owner at N23178-23188. It is a supported nested item, not another direct body child. Its actual full range lies within the paragraph range. Sorting by physical start at N23420 places the earlier paragraph opening first and its nested Drawing second. The picture has no textbox owner and no MC drawing-choice exception in this fixture.
3. PreservedNode for terminal w:sectPr. CT_Body::new creates default_letter section properties at D16773. The body writer emits them after all content at D17362-17364. Direct Word nodes other than p/tbl/sdt are PreservedNode under N21483-21492, so the terminal section is listed by the ordinary story projection. It is not an authored second paragraph or part of the picture. The section begins after the picture paragraph ends.

The optimized layout preserves the same distinction: MainStoryLayout::body_items includes the real child block's projected items and the frame items at N14472-14483, while owner_items returns that list for Body at N14574-14577. story_items then exposes every projection span with its actual index and kind at N37942-37958. It does not filter nested Drawing or terminal section properties.

The independent correct setup invariant is therefore the ordered kind vector `[Paragraph, Drawing, PreservedNode]`, with start retained from the original items[0] and the same original body end. If asserting full physical premises after the existing strict lookup, require one direct paragraph span, one non-direct Drawing strictly inside it and a direct terminal section-properties span after that paragraph. Those are actual scan/owner ranges, not a locator refresh by ordinal. Keep the old locator itself unchanged and do not add a pre-gate source read to warm caches.

Crucially, the direct boundary counts must REMAIN `(0,1)` and `(1,1)`. direct_story_content_items_in at N17209-17236 excludes non-direct items and excludes direct terminal body section properties. validated_content_boundary at N18323-18369 maps the selected original paragraph to that filtered direct list. End returns the filtered count and story_owner_content_end. N17295-17301 places it BEFORE terminal sectPr. Thus one fragment block is selected despite three projection entries. Replacing all expected counts with3 would introduce another incorrect test oracle.

The original public regression chooses story_items index0 through f254_item at R55-59 and the same body end at R40854-40860. It asserts no single-entry story projection. Preserve its exact picture bytes/name/geometry, initial StoryId and index0 paragraph, preparation-before-validation, strict stale guard, section exclusion, real changed-owner negative and every original exhaustion/atomicity tail. Correct only this setup premise using the source-derived projection kinds, then qualify the previously unvisited operations normally. Do not modify production to suppress legitimate nested/default items.

## Smells

None.

## Nitpicks

None.

## Not found and limits

No extra default paragraph, hidden marker item or changed picture input is needed to explain actual3. The three concrete entries are the picture paragraph, its nested Drawing and terminal default section properties. This explains the observed early assertion only. No clone, preparation or owner-byte transition occurred before the failure, so it supplies no semantic RED for the historical stale defect and identifies no shipping byte-changing producer. All byte/fingerprint/physical-owner/boundary/public capture/negative/atomicity assertions still need actual execution.

Only this report was written. No source, progress, plan, runtime helper, Cargo/compiler, target, executable, private controller, environment query, process inspection, probe or held worktree was used or changed. Review END and return to Root for separate remediation.
