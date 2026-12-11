# F391 working pass 2

Defects: 0. Smells: 0. Nitpicks: 0. Q1252 is closed at source level. Actual execution of the corrected preservation body remains pending.

Reviewed only the changed unsafe16 oracle relative to cumulative working pass1 `d33a28c57b096655b16efff265233d05aa6627a2f3b5db7c0ed6d6322dac7fdd`. All ten Source7 members authenticate against manifest `38cd41b2a0afde9ad3eb4500460bffa33a1d16fe6b9e7dfef2916e2c3d4114f0`. The full frozen comparison image is `e7e7aa528293a0826bb6d5f4020bb66c47b75ae38b201e01997050f94879e532`.

The Err branch now always records a failure for the exact sixteen baseline-success cases (`crates/rdocx/src/comparison.rs:33338`, represented by Source7 comparison.rs.fixed). It retains the actual Result/error and byte-atomicity diagnostic. It can no longer accept a final-mark refusal as equivalent to the independently observed baseline Ok2. Every successful count, owner, pending, raw-payload and part assertion remains unchanged, as do the case roster and final strict failure ledger. This closes the specific preservation gap without changing unsupported-input policy or the real later-header refusal expectation.

Independently compared the complete before/after files outside that named function and the entire success branch through its final ledger: they are exact. Production, revision, all other tests and HLD remain on the cumulative pass1 source/evidence chain. Its full grammar, actual source/owner/reference census, complete selection, marked exclusion, publication/count/transaction, part-retention, callers and structure assessment remains applicable. No repeated confirmation audit of unaffected product code is claimed.

Historical OLD and fixed Ok2 observations remain evidence about those actual epochs. They do not substitute for executing this strengthened test on Source7. The coherent named-fault batch must qualify corrected GOOD and classify real semantic failures independently, with no compile/setup/101 automatic kill. Source6 legacy qualification and its three unused-name correction remain separately actual and applicable.

Canonical Q1252 adoption is recorded at31efbe5a. Worker plan reconciliation remains a preparation responsibility, not an extra product mechanism. Named faults, scoped strict checks, installed/CLI, original contributor/native deletion/repaired Word/SDK, original F287 controls and full sprint/final gates remain due. No completion or provider-prefix claim is made. No source, plan, scratch, Git, runtime, target or compiler operation was performed.

END. Review-only lease released.
