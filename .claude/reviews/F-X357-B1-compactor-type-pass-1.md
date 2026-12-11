# F-X357 B1 compactor type, pass 1

**Reviewed:** Actual fixed Native33 compiler failure and its exact frozen source. Runtime worker357 `.claude/scratch/F-X357-B1-fixed-native33-results-20261128`, manifest `6a0aff1be6d9814bd0c368cb5bb662bb62e179cd18fb6b014ae495730764191e`, all 14 members authenticated. Source is shared-source2 `styles.rs.fixed`, SHA `534ac5cc93d2816679dac242f6ea6ebb26fda3f7d1dbf606164f47728ebf9ac1`, present in both actual LIB PRE and POST guards.

**Verdict:** 1 compile defect under adopted Q1274, 0 smells, 0 nitpicks. No fixed runtime or semantic RED credit.

## D1, compaction write cursor has an ambiguous integer type

Immutable shared-source2 `styles.rs.fixed:1461` declares `let mut write = 0`. Its first method call is `write.checked_add(count)` at line 1468. Actual compiler JSON in `F-X357-B1-fixed-native33-results-20261128/LIB.stdout:31` reports E0689 at that exact expression and identifies the untyped binding. This is the sole compiler error. The stderr summary records failure to compile the lib test, not a test assertion.

The intended domain is unambiguously usize: omissions contain `Range<usize>`, count comes from their checked index subtraction at source line 1463, and write is the Vec destination index at line 1470. The narrow correction is `let mut write = 0usize`, or the equivalent explicit usize binding. It preserves the zero value, checked arithmetic, physical offsets, range prevalidation and in-place copy order. The compiler's illustrative i32 suggestion is not the appropriate domain for these Vec indices. No cast, alternative algorithm, helper or assertion change is needed.

## Actual frontier and applicability

`LIB.RECEIPT.json` records one actual started and waited child, exit 101, artifact null and exact guards. All seven catalogues and seven bodies are explicitly unvisited in `UNVISITED.json`. There is no current fixed artifact or actual B1 output. Earlier OLD outcomes are not reclassified by this compiler-only assessment.

The ended namespace/product logic assessments and corrected independent test-oracle assessment remain preserved for their exact source scope. This diagnostic adds the actual type defect that those source reviews did not establish as compiled. The proposed scalar annotation changes no namespace policy, expected range, test input, selected-buffer ownership or semantic assertion. Actual compilation and the finite fixed cohort still must qualify the corrected successor before any runtime claim.

Only this report was written. No compiler, source, product, target, Source-provider or stopped-work operation occurred.

END. Review-only lease released.
