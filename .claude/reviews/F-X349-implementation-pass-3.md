# F-X349 implementation pass 3

Ended independent affected implementation review after the actual Q929 source changes. Defects: 0. Smells: 0. Nitpicks: 0.

## Exact scope

Read the final lint-tail HANDOVER first, the canonical Q929 amendment and the ended full pass 2. Authenticated all 29 ordinary members of active worker `.claude/scratch/F-X349-Q929-lint-tail2-20261125`, manifest SHA-256 `ae8fb5ac1874a73b45527c12638d53ba6a50150852a0150843b6e7c0c3f6ec6e`. Read `DELTA-FROM-FULL2.diff`, both edit chains, type-expansion proof, final seven-file pins and recorded gates. This is an affected review of real changes, not confirmation of unchanged source.

Independently reconstructed the first lower correction from immutable full-pass-2 lower f4e7d31c to 1ab68069, then the final test-borrow corrections to `fcaf074df5f448c907604eb5c5cc67f633728939508cf994f6635f51d0c24885`. Every intermediate hash and literal uniqueness check matches. Reversing both edit stages recovers the complete original lower source exactly.

Reconstructed Markdown `b1867f3f98166932b1c07faeff8a22f5f7892fa3fe39885a0642be893d6cccd5`. Removing its private alias declaration and expanding the three return spellings recovers the entire original Markdown source 6ee2c335 byte-for-byte. HTML emitter 192a41, HTML tests efd74, Native document e6fc3623, regression 58e3b0e7 and HLD10 585a3cc2 retain their exact clean full-pass-2 identity. No live mutant source or executable was queried or executed.

## Source assessment

At lower `text.rs:6819` and `:6830`, the actual paragraph is already borrowed through `Arc::make_mut`. Removing its extra borrow preserves the same immutable coercion for the same helper call and argument, with no new evaluation, mutation, error or lifetime behavior. The separate owned paragraph call retains its required borrow.

The predicate at `text.rs:26890` retains all ten true content patterns, including every SpecialCharacter. Its properties-first Boolean short circuit and nested iterator `any` behavior remain exact. The new `matches!` expression has the same catch-all false behavior as the previous Boolean match. SoftHyphen has not been excluded again, and no accepted variant or ordinary content policy changes.

The three test borrow removals affect actual already borrowed reopened paragraph values. Their expected text, selected fields, ownership premises and assertions remain unchanged. They neither create a new reopen route nor weaken its checks.

The concrete private nongeneric `MarkedPieces` alias at Markdown line 767 names the existing `Vec<(String, Marks)>` type used by three actual collectors. It is not a wrapper, new abstraction layer, conversion, API or new generic parameter. No collector body, mark/link/code policy, ownership or lifetime changes. The transparent whole-file expansion proof supports carrying the unchanged consumer and mutation assessment through this spelling correction.

No affected correctness, panic, OOXML preservation, test-contract or structural defect was found. The full pass 2 assessment and closure of Q926/Q927 remain applicable to all unchanged material. No lint suppression, API, module, file, feature flag or expected-value change is introduced.

## Actual evidence consumed

Read the earlier lint-correction HANDOVER and authenticated all 51 ordinary members of `F-X349-Q929-lint-repair-20261125`, manifest `869d40baa8b4b705fe6e318fbf37dfa4130234807b3dc00a8a8d136f593cd396`. Joined its actual fresh compiler records, positive exact catalogues and passing ordered-scalar and soft-only bodies. Its M07 same-family soft-only-exclusion variant compiles and reaches the exact typed-cache Some assertion failure, then restores all seven source pins. The original later strict failure remains a failure, not a successful final gate. The last three test-only borrow changes do not alter that actual predicate, selector or assertion.

Also authenticated the 244 ordinary members sealed by the remediation `RUNTIME-MANIFEST.json`, SHA-256 `0a7a6c708be89a47fea85d0bce925859bfbae69b5e082a40fd9402363abcea62`, after reading its runtime handover and exclusion list. This packet contains descriptors and ordinary evidence, no executable copies. Joined the actual fresh HTML compiler record, ten positive exact catalogues and ten passing bodies. Those include fourteen property observations, four enclosing-link observations, earlier eight deferred-payload cases, 120 lifecycle rows, 23 authority states, both refusal fallbacks, DeletedText four-case control, special/literal controls and ordinary bold/italic. The post-installation child premises remain actual current-test assertions. No combined XML ingress or F395 claim is made.

The actual changed-path M12 replay compiles and reaches RL versus LR in the named eight-case payload body, with exact seven-file restoration. Together with the current M07 replay, this supplies the two changed-family sensitivities. The remaining twelve qualified mutation families retain their prior finite source applicability, including transparent return-type expansion where relevant. Initial M05/M07 survivor attempts remain uncredited. No broad replay or new kill count is invented for equivalent lint spellings.

The final combined strict Clippy request selects rdocx-oxml, rdocx-html and rdocx with all targets, all features, locked/offline/jobs 2 and `-D warnings`. Its actual result is exit 0 in 34.67 seconds, with the final seven source pins equal before and after. Subsequent formatting, prose, generated-adapter and diff checks each exit 0 with their exact recorded command arrays. These are actual scoped gates on the reconstructed final source. No earlier failed attempt is relabelled passed.

## Disposition

The final affected source is clean with explicit 0 defects, 0 smells and 0 nitpicks. Normal prepare, structured handoff validation and integration remain the integrator's next lifecycle work, not outcomes issued by this reviewer. External actual-reader union, full workspace/native/Word/schema/hash49/F286/hosted CI/SemVer and all final sprint gates remain pending. F395/F396 obligations remain separate and unwaived. No additional confirmation pass is earned absent a real subsequent change or affected integration concern.
