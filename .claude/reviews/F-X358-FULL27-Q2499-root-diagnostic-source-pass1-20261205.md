# F358 FULL27 Q2499 affected source review pass1

Defects: 1. Smells: 0. Nitpicks: 0.

Scope is the sealed different-author FULL27 getter correction and temporary diagnostic delta. All79 PROJECT manifest members authenticated. No source, progress, runtime, target or shared-state changes were made by this review.

## D1: Run and Paragraph diagnostics instrument different functions

`.claude/scratch/F-X358-Source16-namespace-implementation-20261203/CHECKPOINT-CURRENT-FULL27-Q2499-ROOT-DIAGNOSTIC-20261205/DIAGNOSTIC.text.rs:105132` declares `ruby_current_ct_pbdr`, but its gate and first return label at105138/105145 report `ruby_current_ct_p`. Likewise the declaration at106329 is `ruby_current_ct_rpr`, while its labels starting106342 report `ruby_current_ct_r`. These are actual ParagraphBorders and RunProperties comparisons, not the selected Paragraph and Run owner predicates identified by the labels and HANDOVER.

The actual owner predicates start at `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/CHECKPOINT-CURRENT-FULL27-Q2499-ROOT-DIAGNOSTIC-20261205/DIAGNOSTIC.text.rs:112615` (`ruby_current_ct_r`) and112899 (`ruby_current_ct_p`). Their reached false exits, including112629/112634 and112907/112912, have no new diagnostic. Therefore a Run or Paragraph refusal after an already successful header comparison can remain unlabelled, while a property-helper failure is attributed to the wrong owner stage. This prevents the proposed failed-case run from providing its advertised causal discrimination.

Use exact function boundaries, including the lifetime parameter, to instrument the intended two owner predicates. Give any intentionally retained property-helper diagnostics their actual helper names. Preserve each original lazy predicate, restoration and return seat, and regenerate the label map and exact normal inverse. Do not infer a product repair from the currently mislabeled output.

## Unaffected assessment

The sole normal change at `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/CHECKPOINT-CURRENT-FULL27-Q2499-ROOT-DIAGNOSTIC-20261205/NORMAL.text.rs:64201` uses the existing `cached_result_physical_runs` getter. Its existing implementation at21460 returns the original physical cache when unchanged without requiring the typed-projection/display qualification of `cached_result_runs` at21432. The fixture retains its actual child parse, two-Run count, scalar edit and subsequent collapse/order assertions. No production getter change is included.

Independently stripping exactly six inserted cfg(test) local gates,114 inline fixed-label statements and the one fixed final-false label reconstructs the entire sealed NORMAL image byte-for-byte. Thus the diagnostic delta itself retains all original predicates, evaluation order, work calls, loans, restores and returns. The statements expose only fixed labels and existing invalid booleans on the three exact thread names. They do not add a Source permission or work allowance. The wrong-function placement above remains the single blocking diagnostic defect.

All22 selectors remain present. Other21 source files and normal production are unchanged in the authenticated packet. No compiler or runtime qualification is awarded. The diagnostic inverse must continue restoring the corrected normal getter epoch, not FULL26. Review ENDED after this report.
