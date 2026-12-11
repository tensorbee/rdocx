# F359 Q391 current REG, corrective runtime pass 2

Defects in the corrected evidence: 0. Smells: 0. Nitpicks: 0.

Disposition: correct the already registered Q398 provenance error in pass 1, while retaining the actual twelve current Rust body passes and exact public-history evidence. The original packet and pass 1 remain untouched. This report supersedes only the incorrect identification of the enclosing tool's exit status. It is not a new execution, semantic RED, formal source audit, work/funding proof or feature acceptance. The reviewer authored neither F359 implementation nor pass 1.

## Q398, observed shell status versus failed child

Pass 1 incorrectly says that terminal 0d246f exited 1. The Q398 clarification records the original enclosing exec result as chunk 0d246f, exit_code 0, with a real Python traceback ending in AssertionError. It also identifies the following successful output-path preflight, which determined the shell's final status. That status must not be presented as the Python reducer's own numeric completion status. Evidence: `.claude/reviews/F-X359-q391-current-reg-runtime-pass-1.md:35` and `.claude/scratch/F-X359-q398-review-status-context-20261121.json:2`.

The Python reducer visibly failed. A child exit of 1 is inferred from its unhandled AssertionError, not separately captured as a tool terminal. The original METADATA-FEEDBACK exit 1 therefore denotes the inferred unsuccessful child, and is not an observed enclosing tool exit. The earlier Q397 shell context already distinguished these statuses but did not make the child-inference limit equally explicit. Evidence: `.claude/scratch/F-X359-q397-reducer-shell-context-20261121.json:2` and `.claude/scratch/F-X359-q391-current-reg-run-20261120/METADATA-FEEDBACK.json:2`.

The clarification is explicitly later transcript-derived recovery. It is not an original prelaunch receipt, a newly recovered separate child-wait result, or this reviewer's independent process observation. Its SHA256 is efc1d0c8f828beb54b34adf7e2c7a790ec9f031640a2a2b1ae69134ee5408a1f. The earlier Q397 context hashes to 57f9426d27371bee8527c643f2a37a2bd34b16d330be1c5da32dccee3aa015d4. This correction consumes those preserved records and the original raw test evidence without rerunning the reducer, compiler or Rust bodies. The failed reducer remains metadata feedback after successful Rust execution, with no semantic RED. Selected correction authority is `.claude/plans/F-X359-design.md:1109` and `.claude/scratch/F-X359-progress.md:519`.

## Reauthenticated current source and actual outcomes

Independently authenticated all 39 retained runtime members by length/hash against `.claude/scratch/F-X359-q391-current-reg-run-20261120/MANIFEST.json:2`, SHA256 a2d1480ed602f6a5d700f90a2ff36958dac61588541f2d711ee1978afef6a6f5. Independently read and hashed all 5567 actual frozen source/configuration inputs with zero mismatches against INPUTS.json:2. Field source remains bd341cf5d2da3cf79fbaad0cc7df36b38d2cd40c690bb95a8bf07207e4693c60 and the regression entrypoint remains 7105240d3b3eae807c18fdb9fdaa8b166845426dc86f3828d848d488e616946b. No source or test expectation changed for this corrective pass.

Actual compiler19027/3adcb5 records exit 0. Its raw JSON stream contains the exact selected nonfresh regression_test artifact, no compiler-message diagnostics, and a successful final build-finished event. Its retained executable independently hashes to 6bab5e16ea9318db5cbd8830c39aba5e6b984ce5c23245f96551071772aa1a0f, matching its own compiler result. Profile debug assertions and overflow checks are enabled with opt1. Evidence: current-reg compile-result.json:2, compile.jsonl:1 and regression-test-executable. This authenticates already completed compilation, not a compiler invocation by this review.

Matched all twelve SELECTORS in order to their BODY-RECEIPTS and raw individual stdout. Each exact member appears once in the completed discovery catalogue. Each body actually runs one selected test, names that member and ends one passed, zero failed, with its own exit-0 completion receipt. The first eleven are the functional REG bodies and the twelfth is the public-history body. Evidence: current-reg SELECTORS.json:1, discovery.stdout:1, BODY-RECEIPTS.json:1 and body-1.stdout through body-12.stdout. The discovery catalogue grants no execution credit to unselected tests.

Body 6's initial yielded session61222/chunkb7e062 is separately retained. Its completion78375c explicitly exits 0 and agrees with its complete single-body stdout. It receives completion credit from that actual ended receipt, not from its initial yield. The history body has its own terminal200e88 exit 0. Evidence: current-reg BODY-RECEIPTS.json:49 and RESULTS.json:2. This corrective pass does not redo the formal code audit or enlarge the criteria established by these original unchanged bodies.

A review-local read initially assumed that INPUTS.files was a list and raised TypeError after packet-member authentication. That failed metadata read received no input/artifact/body/history credit. After reading the actual dictionary schema, a separate completed read verified those checks as stated above. This was reviewer metadata feedback only, with no change to the sealed evidence or source and no compiler/test execution.

## Exact history evidence retained

Independently extracted the literal F359_MATRIX4_PUBLIC receipts from current body-12.stdout, including its first ADMITTED record following the test-name prefix. There are exactly 24 ADMITTED, 96 REPEAT and 24 RESULT records, for 144 total. Each admitted row has four successive rounds 1 through 4, each reporting stable=true, allocations=0 and xml_delta=0, then its own pass=true RESULT. Admitted/final row names retain exact order. Evidence: current-reg body-12.stdout:3 and HISTORY-COMPARISON.json:2.

The inferred 120-repeat expectation was wrong because it omitted the separate 24 final RESULT records. The corrected count does not alter a test expectation, raw body or actual result. The reducer's failure does not invalidate the successful body, and the later successful shell preflight does not turn the failed reducer into success. Both observations remain distinct.

Independently authenticated all thirteen members of the original M8 baseline packet, manifest SHA256 cb9a60353f0b9de802a561e123c504fe9e7d22e7386e6be59c5570f521a7efa8. All 144 current receipt strings equal that historical stream literally and in order. Joining them with newline and no trailing newline gives SHA256 37b0fab8286a0100678ad55e7420a482cd479140b13aa4c2fd24103ab4ff3aec, matching the retained comparison. Evidence: `.claude/scratch/F-X359-ordinary-M8-baseline-20261120/MANIFEST.json:2`, its body.stdout:3 and current-reg HISTORY-COMPARISON.json:2. Historical equality supports unchanged observed rows. It is not reuse or relabeling of the old execution as current.

## Corrected disposition and limits

The finite current REG disposition stands: eleven actual functional bodies and one actual public-history body pass on the authenticated current source, with 24 admitted history rows, 96 repeats and 24 final results. Q398's incorrect terminal attribution is corrected here. No original failed diagnostic, packet or review was rewritten. There are no additional defects, smells or nitpicks in this corrected bounded evidence.

Per-row reported zero allocations and XML deltas do not establish a global allocation/work/storage ledger, ordinary-copy attribution, complete Source/resource funding or performance budget. Positive revision-width, wider nested/path/storage criteria, earned scoped gates, provider/default/lifecycle obligations, HLD/formal lifecycle, microscope and final integrated riders remain separate. No NativeAll, broad suite, semantic RED, source remedy or full feature closure is granted.

Only this fresh review report was written. No compiler, test executable, source edit, process probe, network action or remediation occurred. Review ends here.
