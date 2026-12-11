# F-X358 Source23 revision 2 contract review, pass 2

Independent changed-contract review after the completed nonzero pass 1. Read the full operative revision 2, preceding opaque-font fixture proposal and current source for the map, splice, cross-run endpoints, observation sites and selected existing tests.

Defects: 0.

Smells: 0.

Nitpicks: 0.

## Scope and previous findings

The sole plan reviewed is 1620835 bytes, SHA-256 0e03f51eecf5e83fbed85f12eaee7b38e1d90d2b8391be2dc584a476ebaf5f12. Its operative revision begins at .claude/plans/F-X358-design.md:9075. The original nonzero review remains retained at 99f1c641f04a91faef4da6af9baa0fcc58dccfe4e4e7c2bbec94550284a1a269. No old failure or unvisited tail is relabeled successful.

Q2059 closes review D1 at plan:9079 and :9099 by explicitly selecting the existing fallback test's erroneous first subcase. The independent Text(a), Text(ba), needle ab and replacement x oracle becomes retained slots (x,a) and full text xa. Count1, unavailable direct route, valid observation and map-work requirements remain. The complete old function from its cross-run fixture onward must remain byte-identical and actually qualify.

Q2060 closes review D2 at plan:9081 by selecting the missing matched Text components in both endpoint runs. This expressly supersedes the earlier all-cross-run-code-unchanged wording. It does not conceal the cross-run defect as a successful consequence of the same-run repair.

Worker citations below refer to ../rdocx-s961-f-x358-codex. This is contract assessment of frozen Source22, not applied-source approval or an implementation grant.

## Mapped interval and owner preservation

The prescribed algorithm matches the actual CharMapping at crates/rdocx-oxml/src/placeholder.rs:2338 and matcher dispatch at :1781. A same-item match preserves its complete old branch. A same-run multi-item match uses each real Text's mapped endpoint, installs replacement once into the first suffix, clears only matched intervening Text and removes only the selected last prefix through that Text's actual UTF-8 character end. First prefix, last suffix, non-Text owners/order and empty Text slots remain.

For distinct runs, the actual old first/last edit_run calls at placeholder.rs:2461 and :2480 retain their order and original manual endpoint operations. Additional clears cover only later Text items of the first endpoint and earlier Text items of the last endpoint. These bytes are all inside the admitted match. The last endpoint's existing empty-Text retain step, strictly-middle-run cleanup at :2505 and the caller's emptied-run/anchor/wrapper/install behavior remain unchanged. No non-Text component or Ruby-bearing run is treated as disposable empty text.

The char map is rebuilt at placeholder.rs:1729 after each edit. Keeping component order and performing last-run removal only at the old point preserves the actual next mapping rather than reusing stale indices. The proposal retains zero-width handling, search resume after inserted bytes, same-stretch admission, rejected-crossing behavior and direct-retention unavailability for distinct run/content indices at :1756. Literal and regex keep their shared ordinary Text domain. Ruby base remains outside that matcher, while full paragraph text must retain it once. The strict Z versus ZBASE projections remain distinct.

## Exact observation equations

The equations at plan:9103 and :9107 agree with actual source observations. build_char_map enters slot8 and finishes slot9 at placeholder.rs:2354 and :2380, adds each real Text byte to slot10 and each scalar mapping to slot11. replace_text_bytes at :2419 enters slot21, finishes slot22 and records the three actual copied output segments in slot23. Its requested output length is L-(b-a)+U. literal_work_capacity at :154 retains a maximum, so metadata slot6 is the requested-length high-water value, not a sum or allocator/RSS measurement.

For the corrected same-run opening fallback subcase, actual map streams are aba then xa. Thus slots8..12 are [2,2,5,5]. Actual splices a to x and ba to a each copy one output byte, giving slots21..24 [2,2,2]. These values follow independently from the fixed input and selected operations.

For either fixed cross-run ASCII discriminator, maps are abc then X, giving [2,2,4,4]. The existing first/last endpoint operations remain manual and retain their old observations. Exactly one newly required full clear of b calls replace_text_bytes with zero output, giving its named splice contribution [1,1,0]. The contract correctly avoids rebilling the old manual endpoint work or suppressing a reached clear. Empty intermediate Text needs no artificial splice. General formulas remain attached to actual operation sites and observation validity, not manually assigned expected counters or new budgets.

## Fixture and qualification duties

The persistent opaque FontTable fixture remains source-backed: Native document.rs:32820 resolves the actual internal main relationship and :32915 retains its part name while the optional parser result becomes None. Lower font_table.rs:132 rejects the well-formed foreign root. Native document.rs:34358 reconstructs these fields from the real package, and :60399 preserves the embedding-policy bypass and exact unmodeled-table error. Genuine from_package success, exact relation/name/bytes, model=None and embedding not false must hold before the initial no-font positive, after reopen, before the fresh required negative and through failure custody. No loader or font error oracle changes.

The prospective existing-module endpoint test at plan:9117 must qualify literal and regex, both endpoint directions, both multi-item endpoints, actual middle runs, independent Unicode/prefix/suffix/repeated matches, empty replacement, retained Ruby/non-Text/source state, spacing and no-match custody. The existing Source22 failed fixtures and their strict oracles stay exact. Verified all twelve explicitly named existing lower partner functions in current source. The complete old fallback-work body and six old Source22 note/lifecycle partners remain mandatory, alongside the Source22 affected Native/lower tests. A new test name is correctly labeled prospective, not already callable or passed.

The Q2061 erratum at plan:9128 distinguishes the historical adopted Q2034 review hash from its current punctuation-only successor. It does not rebind source/runtime evidence or change the substantive ordinary-invariant contract.

## Limits

Only this review file was written. No source, progress, plan, formatter, compiler, Cargo or runtime action occurred. No F405 or held tree was inspected. The work values above are source-derived expectations, not measured results. Source23 still needs INT adoption, bounded author grant, independent applied review and coherent actual ordinary qualification. No repaired behavior, provider union, G1, LOCAL, full-feature completion or gate waiver follows from this clean contract pass.
