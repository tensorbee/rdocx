# F-X391 Q1247 evidence erratum pass 1

Defects: 0 in the actual controller behavior reassessed here. Smells: 0. Nitpicks: 0. The prior Q1247 controller-defect finding is withdrawn as factually incorrect. This erratum supersedes that finding while preserving the ended report and actual evidence unchanged.

The earlier report `.claude/reviews/F-X391-fixed-native3-runtime-pass-1.md:3` and lines22/24 incorrectly state that the selector regex is double-escaped, the stream join is literal backslash-n and all six exact_body_pass fields are false. I accepted a misleading displayed escape representation and repeated the false-flag claim without checking the original qualification JSON. The immutable actual bytes contradict those statements. No controller correction or product rerun is justified by them.

Independently reauthenticated all117 original runtime members under manifest `a6ff0a9f824c8a3dabbc194407c6bd196a30193430e474e37ce4e99b2ab2161d`. AST parsing of actual RUNNER.py at line108 gives the regex suffix character codes32,92,46,92,46,92,46,32, meaning space followed by three correctly escaped literal dots and space. The actual join constant at RUNNER.py:100 has character code10, a real newline. These are parsed constants, not interpretations of JSON-rendered display escaping.

Each original `.claude/scratch/F-X391-fixed-native3-results-20261128/BODY1.QUALIFICATION.json:4` through BODY6.QUALIFICATION.json:4 records exact_body_pass true, with actual_exit0. Independently evaluated the same simple data predicate against each authenticated saved stdout: actual exact selector prefix, exit0 and one-pass/zero-failure footer all hold. This evaluation reads saved text only and does not import or execute the controller or product.

Also independently authenticated the four-member documentary packet manifest `acbea159313078c45051593a3dafd10c0c879a52cb250c400717d57ba6e88e94`. Its DATA-HELPER.py:3 newline and line11 regex constants are identical to the original constants. CORRECTED-REPORTING.json:12 and the other five corresponding rows explicitly record original_exact_body_pass true. Its HANDOVER.md:5 narrative claiming changed escape semantics is therefore also incorrect. The helper's true results corroborate original reporting, rather than repair it. Preserve that packet as historical evidence of the mistaken interpretation, without treating it as a necessary correction or additional product qualification.

The correct actual conclusion is unchanged: all thirteen direct children exit0 and all six original body qualifiers are true. Primary12, unsafe16, selector7/eight partial steps, mixed count6/five actual Field publication roots/retained graph, orphan P01/P10 and the unchanged marked-custody consumer retain their genuine finite GREEN observations. The source component verdict and remaining matrix/mutant/scoped/full/native/final debt are unaffected.

The original report SHA `56de61ad6ec5670359b7ee34a7e6de56c47f5f694df4c6f6f834a1f242bf1890`, original runtime117 and documentary correction4 remain immutable. Root can reconcile Q1247's registry disposition to refuted/withdrawn under the existing workflow. This report makes no source or acceptance-state change itself.

Only this erratum was written. No controller/product import, source, plan, tracker, scratch, Git, compiler, runtime, target, UI or process operation occurred during reassessment.
