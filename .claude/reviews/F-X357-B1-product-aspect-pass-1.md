# F-X357 B1 product aspect, pass 1

**Reviewed:** Immutable canonical `.claude/scratch/F-X357-B1-product-review-freeze1-20261128`, manifest `90e88e19cdb0b9b9659dcbfd96ede7345c4962a520a85779d52011477f77038c`, all three members authenticated. Styles after-image `d671c841baebaca4d4f0574138ca2a3bea9a855d96e41ebd2be5a594d1065f13`, before-image `0f10f3b7fec29235756ac7a0c1939ab17504873107d29ba851e0e57ba4a91e35`. All product citations below refer to the frozen after-image. The canonical plan read epoch is `b3b0f800b281106306be77f4ed5e4972b5829c1d29bb862e30ab1d19046a356c`. This is product-only source review. New tests, Native implementation and runtime qualification are separate.

**Verdict:** 1 defect, 0 smells, 0 nitpicks.

## D1, qualified Style unit-root declarations are never considered for omission

The governing plan explicitly includes actual Style roots and their emitted extra attributes (`.claude/plans/F-X357-design.md:89`, `F-X357-design.md:90`). It requires actual same-prefix/same-decoded-URI declaration removal at qualified modeled style/default/property roots, while preserving required rebindings and unknown roots (`F-X357-design.md:37`, `F-X357-design.md:71`).

A concrete reachable Style producer exists. Frozen `styles.rs.after:4651` constructs the actual `w:style` header, line 4657 forwards its real `extra_attributes`, and `push_style_attributes` at line 7764 writes every such attribute through the existing escaper. A valid modeled style can therefore emit an explicit `xmlns:w` equal to the actual full-publication parent's Word binding. This is a promised eligible unit root, including a style with no modeled property children.

The new planner counts only `StylesPublishedRoot` entries and immediately returns no omissions when that count is zero (`styles.rs.after:1301`, `styles.rs.after:1315`). Those entries describe selected descendants, while the actual style opening belongs to the separate published unit. Even when descendant entries exist, the unit opening is processed only with `omissions=None` at line 1372. Recorded roots must begin after that unit opening at line 1384, and only those descendant openings receive an omission vector at line 1406. Thus the redundant actual Style-header declaration cannot be removed either with or without property roots. This is a supported acceptance-contract gap, not an observed output-corruption or runtime failure claim.

Include actual qualified unit headers in the omission domain using their existing concrete producer identity and completed unit proof. Do not infer unit ownership from arbitrary QName-looking raw XML, mint an extra reader certificate or require a property child to make the unit root eligible. Keep the full-publication root as destination context. Preserve exact source-root replay and unsupported alternate-buffer decline behavior. Add a real Style-root positive with and without property roots, plus required-rebinding/foreign/unqualified counterparts. Audit the other explicitly promised unit-root family against its actual reachable producer, without inventing a redundant declaration on a writer branch that does not emit one.

## Other affected product paths examined

The public None/Some paths retain pending-first behavior and exact returned-buffer ownership. Actual parsed openings move from mandatory unit qualification into the lexical phase, avoiding a second root read or duplicate whole-body comparison (`styles.rs.after:343`, `styles.rs.after:358`). The preexisting strict reader/model/role/parent/generation proof remains the prerequisite for descendant membership. No arbitrary raw descendant traversal or generated-origin claim was added.

For descendants that are reached, the scope mechanism compares the same actual prefix and normalized decoded URI, treats default namespace separately, installs retained local rebindings, and restores ancestor state on frame exit. Different aliases with equal URIs do not count as the same prefix. Unprefixed attributes correctly remain outside the default namespace. Reserved xml/xmlns constraints and duplicate expanded attribute names are checked before retaining a header's omissions. Lexical or namespace ambiguity blocks that subtree and rolls back its newly collected ranges. Sibling restoration and explicit parent/end checks prevent borrowing a preceding sibling's namespace frame. No additional defect was established in these paths.

The lexical deletion routine validates the actual token offset, exact key bytes, XML-S separator, equals sign, quote and closing delimiter (`styles.rs.after:1119`). It removes one immediately preceding separator and the declaration, preserving all other bytes. Attribute-order output is collected in physical root order with parent-before-child sorting. Final overlap checks reject invalid deletion order. Allocation and coordinate failures propagate rather than becoming namespace ineligibility. Scope strings, undo entries, frame stack, ordering and omission records are actual transient work, not Source admission or a free-memory claim.

The low-level compactor validates every range before mutation, copies surviving segments leftward in the same owned Vec and truncates once (`styles.rs.after:1442`). Checked range ordering ensures valid copies cannot extend past the original buffer. `CT_Styles::to_xml` consumes this actual plan and applies its ranges at line 7342. Fragment/read/source writers remain outside this new compaction call. No additional compactor or error-priority defect was established.

## Limits

The freeze's entire test module is byte-exact to its before-image, independently compared. The sole author is still completing later test authorship. No compile, actual omission output, fixed reader result, performance result, meaningful mutant or full feature qualification is supplied by this source review. The independently reviewed Native caller aspect remains separate. Later worker product changes require an explicit affected applicability reconciliation before this assessment applies to them.

Only this review was written. No source, plan, runtime, compiler, product, target, UI, Source-provider or stopped-work operation occurred.

END. Review-only lease released.
