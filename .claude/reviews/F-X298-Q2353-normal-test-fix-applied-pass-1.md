# F-X298 Q2353 normal test fix applied pass 1

Independent applied review of Root's test-only repair after the separately ended causal pass3. Read HANDOVER first and reviewed the exact frozen before/after, complete forward/inverse, live matching binding file, original Native identity and canonical adoption. No source or runtime action occurred.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The applied diff implements the adopted causal repair without changing production behavior or relaxing an exact check to a ceiling. Normal focused execution remains required and is not claimed by this review.

## Actual patch and regression scope

The only changed bytes are inside the existing fx268_picture_bridge_preserves_binding_publication_and_refusal body. Outside that function the complete binding file prefix and suffix remain byte-exact. The function grows by411 bytes. The full forward patch applied independently in memory produces the exact afterimage, and the inverse produces the exact original beforeimage. The live binding file equals that afterimage. Native document.rs remains the original5607457-byte SHA2ce1806b28389af30cedd921f47f7c9e6b14db305638e0a8e24fc5e3b21efeff. Evidence: .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/FORWARD.patch:3, .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/INVERSE.patch:3, .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/MANIFEST.json:14.

The three original tuples remain document, bold cell, and bold-plus-current-text cell. Fixture construction, legacy comparison call, measured reset/call/take boundary and all semantic checks before counters are unchanged. Invalid-image refusal/rollback, old held reads, retired held handle, actual inventory/location, exact saved bytes, save/reopen, current selected text and bold preservation all remain in their original order. No deferred-count Vec, diagnostic environment, trace output or extra producer/parser is present in the applied diff. Evidence: .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/document.rs.AFTER:22879, .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/document.rs.AFTER:22897, .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/document.rs.AFTER:22917, .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/document.rs.AFTER:22922, .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/document.rs.AFTER:22931, .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/FORWARD.patch:3.

The ordinary assembly assertion is exact18 for EACH case. Its short comment states the proved distinction: current cell debug saves are a byte fixed point, while the document root order retains two additional source-block writes. The actual predicate operands and complete measured traces were independently assessed in causal pass3, with exact cell byte equality and actual document root-only declaration-order differences. Root explicitly adopted that conclusion. This is a causal current-oracle reconciliation, not merely fitting the observed count. Evidence: .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/document.rs.AFTER:22938, .claude/plans/F-X298-design.md:619, .claude/reviews/F-X298-Q2353-retained-predicate-causal-pass-3.md:15.

The three added exact checks retain useful path discrimination: ordinary normalized-copy5 on cells or7 on document, picture normalized-copy1, and picture canonical-record-copy1. Direct existing-key indexing cannot silently turn a missing observation into favorable zero. No assertion accepts a count interval, suppresses a case or invents a bill. These values are the actual reached current route observations, separately from the complete semantic checks. Evidence: .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/document.rs.AFTER:22945, .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/document.rs.AFTER:22946, .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/document.rs.AFTER:22947, .claude/reviews/F-X298-Q2353-retained-predicate-causal-pass-3.md:37.

## Applicable reuse and genuine remaining execution

Actual Root42822 END lists78 complete cases,77 complete PASS and exactly this one failing picture selector. The Native33 and other binding44 are real whole-body passes. This patch changes neither their functions nor product execution paths. Their existing product results remain applicable provided Root's actual complete source/config/tool/ENV reconciliation confirms this is the sole normal test delta from that qualified producer epoch. Do not turn a changed executable hash caused by this test expectation into an invented product regression or repeat the full78 solely for paperwork. Evidence: .claude/scratch/F-X298-LOCAL78-four-child-continuation1-20261204/EXECUTION1/END.json:4, .claude/scratch/F-X298-LOCAL78-four-child-continuation1-20261204/EXECUTION1/BODY-NATIVE33.stdout:1, .claude/scratch/F-X298-LOCAL78-four-child-continuation1-20261204/EXECUTION1/BODY-BINDING45.stdout:1, .claude/scratch/F-X298-Q2353-normal-test-fix1-20261204/FORWARD.patch:3, .claude/plans/F-X298-design.md:621.

The corrected picture body MUST genuinely pass in its normal form, with temporary instrumentation absent, under a qualified current binding build/catalogue/artifact and the unchanged selected environment. The old failing body cannot be reused as its GREEN, and the diagnostic body remains101. Root owns fresh binding compilation/artifact/catalogue admission, actual focused body execution and predecessor/postauthentication. This review does not authenticate a new executable or declare a passing gate. If a relevant product/config/tool/environment change occurs before qualification, reconcile the affected coverage rather than automatically reuse the77. The corrected focused PASS can compose with the applicable77 to establish the named78-case finite frontier, without claiming a single newly repeated full suite.

F298 plan approval/status and original final riders are unchanged. Actual LOCAL disposition, ancestry, final F286/memory/API and full sprint obligations remain Root-owned until their real evidence is complete. No test or diagnostic result is relabeled by this source review.

## Pins

Authenticated all five source/evidence dictionary members. Manifest SHA-25602bc107091450b12b2c4ffb05485efdfbde9751919f8ba226c1bec20bcea0ed1. BEFORE899843 bytes SHA-256e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9. AFTER900254 bytes SHA-2564a165c9a62ee1717d86d3daea78bcb7e1ad4996b88fae32d2c58039cd216bd08. Forward1011 bytes SHA-2569218da361aabecbb194eec08432da426686ebf414d74d025e8dcf37a89d4e6f4. Inverse1011 bytes SHA-2566e94db62d3b3874a0c254352e483a405fc4cd02ec21ade736d07e8faf280d910.

No Cargo, artifact/target/process/network access, source fix, status or acceptance mutation occurred. END, review lease released.
