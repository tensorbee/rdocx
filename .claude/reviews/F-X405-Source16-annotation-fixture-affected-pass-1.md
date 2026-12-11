# F-X405 Source16 annotation fixture affected pass1

**Reviewed**: the complete863-byte fixture-only diff in lower text.rs, its unchanged annotation validator and contextual setter, the accepted existing annotation carrier and preserved test tails.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Binding and independence

Read HANDOVER first and authenticated all18 members of `.claude/scratch/F-X405-Q1765-source16-20261201/MANIFEST.json`, SHA-256 `e6444c67faa0f4f9884503de27adee513221ca4de0f6a12d960e9ace759e7de2`. All355 current worker source hashes/modes, configuration30 and HLD5 match the packet. Source355 is `1b9a8d27613ee1a7325c5d086f47d2a1765c82060cd8f4739d89506754a6f1df`, progress is `1897793e88b55e4339cf591aa0adc69af643cb4752b5f9e5009630fdbab0c2df` and text afterimage is `9ba9a1a53b02b813fbf03291323e33b23a55755bedcefed7534fab3e8732ab95`.

Exactly one source differs from Source15. Its production prefix is byteexact. The replay equals its beforeimage, and regenerating the full unified diff from the images matches OWNED.diff exactly. Both previously passing source/detached and paragraph callback test functions are byteexact. All354 other sources remain exact.

Read the causal review and authenticated the historical68-member Source15 actual execution manifest `9b967d32f14310d5066b9130d6ffe86e0a272a06d257931232a756ac9fff1a3d`. That execution records BUILD/catalog success, source-applicable BODY01/BODY03 passes and BODY02 failure at the unsupported annotation positive. It does not qualify Source16 or BODY02's later unvisited tails.

I authored neither this fixture nor its Rust. My Q1757 prose is unrelated and excluded. Only this report was written. No compiler, body, Native or target operation was performed. Citations below refer to the frozen Source16 text.after.rs under its original source path.

## Defects

None established in this bounded fixture correction.

## Smells

None established.

## Nitpicks

None established.

## Contract and assertion assessment

At `crates/rdocx-oxml/src/text.rs:42666`, the fixture adds an empty-display CT_R whose content is exactly one typed CommentReference id7 with raw_before0. It follows the original ANNOTATED run at42672. Start id7 remains at boundary0 and End id7 remains at boundary1 at42674/42675. All existing assertions and expected ANNOTATED text remain unchanged.

The exact unchanged validator at `crates/rdocx-oxml/src/text.rs:27985` collects the reference as id7 at run index1. There is one reference ID, one Start and one End. Both positions are within the two-run input, are nondecreasing, have raw_before0 and no child content. The reference is present before marker validation. Start0 opens the range, End1 closes it once, and End1 is at or before reference index1 as required at28034. The final open set is empty and closed/reference counts are both one at28041. This directly addresses the old missing-reference predicate, without altering its policy.

Read the complete validator from the immutable Base Git object as well as both fixture epochs. Its body including final newline remains SHA-256 `cd84532780e3fdadbc001d697904dddc99db0be483245826df4dcf60ae4f7895`. This is the preexisting contract, not a validator relaxation.

The added run follows the same concrete pattern as the accepted existing annotation carrier at `crates/rdocx-oxml/src/text.rs:51726`, with its original text-then-reference input at51746. CommentReference contributes the empty string under CT_R::content_text at10770. Consequently ANNOTATED is still justified independently of any new output. No assertion was changed to fit observed output, no positive was changed to an expected failure and no range requirement was removed.

The actual positive still calls set_cached_runs_with_comment_ranges_with_body_work at `crates/rdocx-oxml/src/text.rs:42671` with the genuine annotated_parent acquired from the original held Field at42664. The public contextual method forwards Some(capture) at7063. Its substantive body still validates the supplied ranges first at7072 and retains the old work and candidate path. The added reference is a real typed input operand, not generated XML enrolled for numerical credit or an allowance change.

The unchanged assertions still require the supported nonempty positive, cached text ANNOTATED, two range markers and successful parent finish. The following real-producer depletion, failed-install custody, locked-error priority and unchanged candidate assertions remain exactly as before. Their first reach and outcome remain unqualified. The earlier BODY02 failure is setup failure, not semantic RED, and neither the correction nor syntax-only success predicts that these later tails pass.

## Disposition

No product, validator, allowance, debug/save policy or old test expectation changes in this increment. Q1765's concrete missing-reference fixture cause is corrected at source level. Fresh Source16 compilation and the separately authorized annotation body remain pending. The two prior passing bodies retain their existing source-bound evidence without being rerun or relabeled as new results. Full F405, LOCAL, scoped/working and final-provider obligations remain pending.

Defects: **0**. Smells: **0**. Nitpicks: **0**. End of review pass.
