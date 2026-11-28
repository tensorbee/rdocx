# F-X357 B1 test aspect, pass 2

**Reviewed:** Only Q1272/Q1273 corrections to the two shared aggregate tests in worker357 `.claude/scratch/F-X357-B1-shared-source2-20261128`. Manifest `e0f14545401846367df757135eecee83f1f0c8bed1128a411ad9989ec246d306`, all 13 members authenticated. Preparation manifest `99446bb74f9c72b47d5c68b768411c7bece3c1c52cef047da35432ad68c7bd55`, all eight members authenticated for source/epoch bindings. Fixed styles `534ac5cc93d2816679dac242f6ea6ebb26fda3f7d1dbf606164f47728ebf9ac1`. Citations below refer to the immutable `styles.rs.fixed`.

**Verdict:** 0 defects, 0 smells, 0 nitpicks in the corrected test scope. Both prior test findings are closed at source level. No actual campaign outcome is claimed.

## Bounded physical target

The property aggregate now constructs an explicit namespace-closed property, including its actual Word binding, before parsing it (`styles.rs.fixed:17117`). It requires that complete property in the conservative fragment at line 17133. After actual root replay, it identifies the Style opening, then requires exactly one complete property occurrence in that Style body's literal fixture at line 17149. The fixture contains one actual Style and one such property. The target declaration search is confined to that corresponding property opening at line 17161, with uniqueness, exact bytes and strict opening containment checked at lines 17163 through 17167.

Thus an identical q/default declaration on the full styles root can no longer become the property's expected deletion. The parent/root bytes remain part of the independent exact output oracle. No expected target comes from the planner's returned ranges. Q1272 is addressed without weakening the same-prefix/default positives or the different-prefix, different-URI and unit-shadow negatives.

## Complete provider-aware lexical expectations

The Style-header aggregate's children=true fixture now explicitly declares the Word namespace on the actual RPr. It finds exactly one complete closed property after the actual Style opening, checks the precise local Word declaration and adds that independent range at `styles.rs.fixed:16987`. The optional eligible Style-header declaration is added separately at line 16983. Therefore children=true cases expect the actual redundant property declaration even when the named Style-header binding must remain. The existing Style-header target search remains confined to its own opening.

The property aggregate likewise always includes the actual redundant Word declaration at line 17172 and adds the q/default declaration only for the literal expected binding case at line 17174. Explicit closure avoids the false premise that the ingress property lacking a binding equals the preserved fragment. Known quotes, entities, spaces and XML-S separator bytes remain literal. Expected ranges are independently sorted and removed from the selected conservative bytes in reverse order before invoking the product (`styles.rs.fixed:17176`). Exact returned ranges and full compacted bytes are still checked. No extra omission is ignored or inferred from the product result. This addresses Q1273 in both aggregates.

The named case table still supplies ten Style-header contexts and ten property-scope contexts. Actual bold/property-presence premises, fragment custody, opaque attributes, entity spelling, independent binding dispositions, valid range checks and reopen assertions remain. Semantic failures accumulate and fail the final aggregate. Premise failures still stop the body normally and must remain actual unvisited limits in runtime assessment.

## OLD/fixed applicability and limits

Independent byte comparison confirms identical complete test modules in `styles.rs.old-with-shared-tests` and `styles.rs.fixed`, with the exact saved shared fragment present in both. OLD production is exact to the supplied qualified pre-B1 before-image. Fixed production retains the independently reviewed prefix `10c6f322db182b03d9e63127ce01f81f6bec0e09f039530be0c1a6b4cd3966e5`, 331,055 bytes. These corrected tests use existing pre-B1 APIs and manual checked compaction, with no dependency on a new private B1 helper. Prior ended finding report `6d1f46ed` and its original snapshot remain preserved.

Preparation does not establish compilation, twenty completed cases, OLD RED or fixed GREEN. Actual epoch grants, guards, fresh artifact, direct waits and semantic outcomes require separate campaign assessment. This is not a controller review, repeated product confirmation or full feature approval. No Native, mutation, scoped or final qualification is inferred.

Only this report was written. No source, prep, compiler, product, target, Source-provider or stopped-work operation occurred.

END. Review-only lease released.
