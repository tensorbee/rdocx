# F-X385 baseline runtime pass 2

**Verdict**: 1 fixture defect, 0 smells, 0 nitpicks. No qualified semantic RED.

## Actual qualification

Read the successor HANDOVER before its members and independently authenticated all14 payloads of worker `.claude/scratch/F-X385-Q1194-tests2-20261128`, manifest `6e3dfea26f120a652584af56680b75738f111c47af7ac7c0528dd84de03a1be9`. Frozen comparison source is `ba0273fe470cd6dcac42925d3b94d03a3fab2b2c955605cd7dc246dee1e094bd`. The Q1194 change formats actual typed guard Results only for diagnostic output. Product source and deciding assertions remain unchanged.

Independently authenticated all37 payloads of actual worker `.claude/scratch/F-X385-Q1194-baseline-native2-20261128`, manifest `a6956475189183596443627ef304a4af41ce4e8b5957eefa0cd2980a6f1ced0a`. Read direct receipts, compiler artifact, catalogue, body raw and ledger. All239 source rows agree across source and every child PRE/POST. Actual compilation child74339 exits0, exact catalogue75125 exits0 and body75155 exits101. The catalogue contains exactly the intended test. Current compiler artifact is a test-profile rdocx library executable, not fallback, with recorded executable SHA256 `9acaf7991ac8c289fb8b093014055e3e9d0bdb6aaeda86ff740c8117297a9fff`. No target or executable was queried by this reviewer.

All12 cases are attempted, all12 fail setup with `F385 physical paragraph count changed`, none completes and no CASE event exists. Raw citations are runtime `BODY.stderr:29` through `:348`, final ledger `:349`, and setup assertion `:352`. An empty semantic_failures list with an empty completed list is not successful semantics. The wrapper correctly preserves failure.

## D1, Q1195, inner-body input violates direct-child helper contract

Citations in the immutable successor `comparison.rs.fixed`: seed section query at37094, tested paragraph query at37146 and resulting setup error at37149. The unchanged helper is at29686-29725 and main_body_source at29527-29585.

main_body_source returns the INNER body interval after the body opening and before its close, with its actual namespace bindings. direct_word_element_spans_in_scope adds only an outer scope and selects matching elements at depth2. It therefore expects a complete owner container. Direct paragraphs and sectPr in the supplied inner body occur at depth1 and are missed. This explains the actual twelve paragraph-premise failures. The preceding seed sectPr query has the same source-level operand defect and can silently omit the seed section, although this attempt does not independently observe resulting section behavior. The later run query uses a complete paragraph and has the correct container shape.

Recommend an ordinary test-only API correction: retain the actual full Word body owner envelope and captured namespace context for direct-child queries, or use the existing inner-story span helper and qualify each real Word paragraph. Preserve exact seed section bytes and original root/body bindings when replacing content. Validate actual full-owner/inner ranges and inherited scopes, without guessed child indices, fabricated markers, changed public inputs or product/helper policy changes. Keep the complete paragraph operand for its run query. A new actual baseline must qualify the corrected recipe before product implementation.

## Coverage limits

Public image construction and normal input reads were reached before the paragraph query, but the complete required source/model/Field/media premises did not qualify. Shared-run validation, typed complex Field and media assertions, both faithful snapshots, analysis normalization, guard Results, public comparison, revision counts, custody and refusal atomicity are all unvisited. No drawing-related product failure or approved-success violation is established. Q1194 now compiles, while the first compile-only epoch remains immutable. R1 qualification, R2-R7 and all later installed, mutation, scoped and final obligations remain pending.

Only this report was written. No source, fixture, plan, scratch, Git, compiler, target, executable or product operation was performed. Review END and report lease released.
