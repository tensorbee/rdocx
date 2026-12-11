# F-X358, B3 lower observation affected source review, pass 2

Reviewed: only Q631/Q632 remediation in `.claude/scratch/F-X358-b3-lower-q631-q632-source-20261123`, against the sealed first-pass source. Ruby authored this correction. I authored neither the correction nor its evidence. The earlier full source assessment remains governing outside these affected changes.

Verdict: **0 defects, 0 smells, 0 nitpicks** in this affected pass. Q631 and Q632 are corrected at source level. This is not compilation, runtime, SourceReady or formal feature acceptance.

## Defects

Zero defects found.

## Smells

Zero smells found.

## Nitpicks

Zero nitpicks found.

## Affected findings and actual source

Q631: corrected `fixed/content_control.rs:1856` supplies `work.mapped_source_record(&produced, map, None)`, matching the third optional operand in the original retained `fixed/text.rs:6121` signature. The actual receiver remains `&mut WordOperationWork` at corrected `fixed/content_control.rs:1829`. The existing optional-map closure, transpose Result, produced buffer/map, lease scope and later old write remain unchanged. The explicit absent batch repairs the arity mismatch without inventing a positive observation or control transport grant.

Q632: corrected `fixed/document.rs:35763` borrows the actual first stored parsed Body slot. Lines 35769 and 35774 observe strong and weak counts. Lines 35780-35782 use `Arc::get_mut` and match the contained BodyContent. Four immutable inspections use the actual stored value's `as_ref` at lines 35835, 35941, 36035 and 36071. These are the contained enum borrows needed for the actual `Vec<Arc<BodyContent>>` type.

The mutable helper's real callers remain at corrected `fixed/document.rs:35863`, `35883`, `35904` and `35921`. Successful source_document reads still precede their actual Field/cache/Ruby edit premises. The strong-count, weak-count and get_mut checks establish mutable access eligibility only. They are not Original, source identity or observation authority. No clone, make_mut, synthetic replacement model or identity waiver is introduced. The same target is edited only after actual uniqueness succeeds. A failed count or get_mut premise must stop as that earlier setup frontier. No execution proof that these premises succeed is inferred here.

The unchanged Field collection and real `fx358_b3_edit_imported_cached_ruby` call remain after this access. Its existing born source Weak, parsed cache, property edit and Field dirty checks remain substantive identity/edit discriminators. The four immutable replacements add no owner or allocation. The unique-access checks are test-only scalar operations and do not suppress later real work.

All source citations above are relative to the successor packet unless the original packet is explicitly named. Original text.rs is retained in `.claude/scratch/F-X358-b3-lower-observation-source-20261122`.

## Authentication and protection reproduced

- Authenticated all 42 direct members. HND SHA-256 is `cb4bd96506e69b3e8868cca73252ec96ac4e2fcf1a944c0934052ab8b9e576f6`. Manifest SHA-256 is `f9e69718cd119a5107a8890ca6aa3f4bff23547630741b930e5fd901e32dae35`.
- Checked all eight before/corrected image identities. Both corrected D images are identical, 1555037 bytes, SHA-256 `f1bc25a9227c9eada739bd01867c9e59a7da0d6ad2285b08b970d4ecfff257cb`. Both corrected C images are identical, 214724 bytes, SHA-256 `e0a1b0c4db4766aab447cde0d828348ec7b1bfdf14a5c8faaa6dbce45a0d43d6`.
- Independently reproduced all four whole-file forward and inverse equations. D changes are exactly the one genuine mutable-access block and four immutable accesses. C changes only the one actual transport operand. Read the affected source and directional changes, not only the metadata booleans.
- Reproduced the complete common-fragment equation using those same five D edits. Names, inputs, expected outputs and semantic assertions otherwise remain exact. Fifteen common controls remain, fourteen D and one unchanged inherited T.
- Independently recovered the complete original D407 old test module in each corrected phase after removing corrected common and reversing the original sixteen declared optional-None adapters. C24 old test module is byte exact. C's full inverse to Source160 is exactly its original extractor None plus the corrected transport None. The other 549 old tests and their source images are unchanged inherited members, retaining the previously assessed total 980.
- Reauthenticated all 89 direct original packet pins without predecessor recursion. Its source and first ended nonzero review remain unchanged. The original sole T publication omission remains the diagnostic/fixed discriminator. This successor changes neither phase behavior nor any T/R/V/N/S image.
- Checked both virtual rosters against their original phase rosters. All 5567 paths and 220 compiler-input paths remain present. Only D/C metadata and hash rows change. Other five proposed images and 213 Source160 compiler identities remain exact. Other 5347 asset content remains inherited. No fresh live-tree receipt is claimed.
- Independently reproduced both complete retained plan/progress append and inverse equations. Their governing scope and author END checkpoint accurately distinguish absent control transport, unique parsed-slot access, unexecuted first premises and Root-only apply/execution authority. The checking-only recovery assertion and pre-execution metadata syntax error are disclosed without misclassifying them as source or runtime outcomes.

## Limits and handback

Actual Tree2 remains under Root's unapplied Source160 authority. No live source, target, Cargo, formatter, binary, controller, process, Native, held-tree or remote work occurred in this pass. Neither the correction nor the original syntax receipts provide compiler or strict credit. All common body outcomes and new ownership premises remain unexecuted. Earlier first-frontier rules and all original source, cost, error-priority, lifetime and unsupported-route limits continue to apply.

No new correctness, type-access, contract, panic, test-protection or structural finding was established in this affected change. The earlier full audit scope is not recertified as a new campaign. Root must consume this report before selecting any apply or execution phase. Full B3, Native/provider/funding, feature, formal and final sprint gates remain open.

Affected source review END. No remediation in this pass.
