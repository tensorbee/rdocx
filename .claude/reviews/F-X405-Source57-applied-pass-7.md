# F-X405, Source57 borrowed parent correction, pass7

**Reviewed**: One expression replacement,1 added and4 removed lines in existing Native field.rs. Root reviewer differs from Source19 author. Read HANDOVER, exact diff, actual outer match and earlier complete affected review/compiler cause.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Evidence and assessment

Authenticated all17 list members under manifest1991660d39c7474b15f67a826e1092ee30bb453fd4e19adebab95484f32ef749. Current Field1925319B SHA418e40923d706e6a8bb1bafdb692ed20a949fbb8a99260b19aa7f79c518e4d3d and progress220148Bdf6e45df retain the complete one-expression inverse, all tests, ordinary None branch, three other Source55 files and all7562 other tracked/354 source inputs. Root's first authentication assumed a map and stopped before writing a review. Actual list schema was inspected and all17 rows authenticated, the same tooling invariant as Q1963. No source or evidence was changed.

At `crates/rdocx/src/field.rs:7287`, the actual Some arm already holds a borrowed parent. Passing it directly to the same comments writer removes the invalid second Option match. The result is still question-marked once before the same note-ID patch and contextual reader, with the same parent and original failure order. No parser, writer, parent, finish or input is added. The untouched None arm retains its ordinary behavior.

This addresses the actual single shadowing cause from Source56 CHECK101, whose historical four diagnostic emissions remain intact. It composes with the full Source55/56 pass6 rather than rewriting that report as clean. The separately authorized current check can run against this frozen source concurrently.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Remaining qualification

Actual current-source compiler success and seven new families plus applicable changed old tests remain required. The retained original-fragment roster/root, broader rich graph, actual provider LOCAL, HLD/API and final riders remain pending. No type/runtime/GREEN claim is supplied by this source review. Only this report was written. Review END.
