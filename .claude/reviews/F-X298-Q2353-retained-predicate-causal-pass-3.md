# F-X298 Q2353 retained-predicate causal pass 3

Independent affected causal assessment of actual Root26458. Read HANDOVER first, then actual existing source operands, temporary before/after patch, restoration and prior trace diagnosis. Only this review is written.

## Verdict

- New defects: 0.
- Smells: 0.
- Nitpicks: 0.
- Existing Q2353 is now diagnosed as a stale exact cell writer-count expectation on the current legitimate byte-fixed-point path. A TEST-ONLY exact18 expectation with the branch-sensitive copy counts below is justified. No production change, counter repair or ceiling is justified.

This conclusion changes the prior unresolved disposition because the missing actual operands are now printed. It does not reinterpret either diagnostic's BODY101 as GREEN or claim a completed LOCAL gate.

## Actual operands close the frontier

All four cell debug saved-output predicates report authored=true, matches=true, path=parse, differs=false, serialized_ok=true, kept=false, record=false and record_part=false. This is not an absent source, cached model match, swallowed serialization failure or retained-record shortcut. The existing real parse matched the current model, the existing original serialization succeeded, and its bytes equal the actual retained package bytes. Evidence: .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:15033, .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:15760, .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:28073, .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:28800.

I decoded ONLY the diagnostic string escaping, without XML parsing or another writer/reader, and compared the printed ASCII fixture strings. The first cell pair has1821 bytes on both sides and is exactly equal. The edited-text cell pair has1829 bytes on both sides and is exactly equal. Both debug saved sides in each case produce the same result. Thus the source inference in pass2 is now an actual operand observation for these fixtures.

The two document saved-output predicates instead report differs=true with the same authored/model/success/absence flags. Both strings have1792 bytes. Their XML declaration prefixes and every byte AFTER the root start tag are identical. The root start tags differ only in declaration order: retained bytes place xmlns:w14 first, then w,r,mc,wp. The current serialized root places w,r,mc,w14,wp. These are actual unequal byte strings, not normalized equal XML being substituted for an exact comparison. Evidence: .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:5549, .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:6424.

The diagnostic source preserves the one original serialization and original Result swallowing. It first executes the old authored/model short circuits, stores the original serialized Result converted to Option, compares those SAME bytes to the retained input and returns that exact differs Boolean. Its print adds no extra writer/parser or favorable absent value. Evidence: .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/FORWARD.patch:33, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-document.rs.AFTER:31149, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-document.rs.AFTER:31159, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-document.rs.AFTER:31168, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-document.rs.AFTER:31178.

## Why two fewer assembly events are legitimate

The unchanged retained-main branch exists to patch canonical relationship/drawing IDs into producer XML when those bytes differ from the current serialization. The old predicate selects it only for a real model match AND unequal current bytes. A true branch reaches package_main_part_blocks, then the source_blocks/canonical_source writer path on these actual document debug copies. In the cells the bytes already match exactly, so that preservation branch is not needed and its two calls are correctly absent. The original complete model match and serialization have still happened. A source-preservation waiver, fake writer bill or reintroduced duplicate write would be wrong. Evidence: .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-document.rs.BEFORE:31123, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-document.rs.BEFORE:31147, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-document.rs.BEFORE:31650, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-document.rs.BEFORE:31705, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-document.rs.BEFORE:34580, .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:15033, .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:15760.

Prior pass2 reconciled every real measured producer notification and its byte sum, excluding the invalid-image/setup/legacy/post-inspection calls. Its decomposition remains applicable: document18 is one binding body-route write, five candidate canonicalization writes and twelve assert_same_reopen saved-output writes. Each cell18 is three binding/initial-candidate writes, five candidate canonicalization writes and ten assert_same_reopen saved-output writes. The two absent preservation writes occur in the latter debug saved outputs, not in a missing live mutation or lost counter update. Evidence: .claude/reviews/F-X298-Q2353-writer-route-diagnostic-causal-pass-2.md:25, .claude/reviews/F-X298-Q2353-writer-route-diagnostic-causal-pass-2.md:37.

The second diagnostic reproduces the same exact current dictionaries for all three cases:

| Fixture | Ordinary assembly count and bytes | Ordinary normalized-copy count and bytes | Picture normalized-copy count and bytes |
| --- | --- | --- | --- |
| Document |18,31352|7,10736|1,1792|
| Cell, bold only |18,30066|5,9105|1,1821|
| Cell, bold and current text |18,30210|5,9145|1,1829|

Each additionally reports picture.canonical_record_copy count1. The complete independent semantic tails, including held-handle retirement, actual legacy inventory/location, exact saved bytes, save/reopen, current cell text and bold preservation, precede the deferred original count failure. The source afterimage retains every original semantic assertion and the20 expectation, merely deferring counts to reach all three tails. Evidence: .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:7771, .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:16959, .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/BODY.stdout:29999, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-py-document.rs.AFTER:22922, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-py-document.rs.AFTER:22935, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-py-document.rs.AFTER:22943.

## Minimal normal patch recommendation

Start from the RESTORED original binding body, retaining its original tuple loop, fixture construction, invalid-image refusal and all semantic assertions. Leave Native document.rs byte-exact and remove neither cases nor count checks. The normal test-only diff should:

1. Change only the ordinary.assembled_current_writer count expectation from conditional cell20/document18 to exact18 for EACH of the existing three cases.
2. Add exact ordinary.normalized_opening_copy count5 for cells and7 for the document.
3. Add exact picture.normalized_opening_copy count1 for every case. Also retain an explicit picture.canonical_record_copy count1 check to cover the actual picture record handback printed in all cases.
4. Add a short causal comment: cell debug saves already equal the retained package bytes, so the two retained-main source-block writes are absent. Document debug saves retain different root declaration ordering and still take that branch. These assertions are exact current path coverage, not general API guarantees for arbitrary documents.

Use the existing dictionary keys directly, without a missing-key-to-zero fallback. Keep semantic assertions BEFORE these work assertions. Do not assert hardcoded byte totals because the question is actual route count, and the existing full byte/legacy/reopen checks already protect semantic publication. No new file/module/API or source allowance is needed. The temporary diagnostic Vec/deferred-count scaffolding need not remain in the normal body. Original source location: .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-py-document.rs.BEFORE:22917, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-py-document.rs.BEFORE:22922, .claude/scratch/F-X298-Q2353-retained-predicate-diagnostic-proposal2-20261204/rdocx-py-document.rs.BEFORE:22938.

The new exact copy counters discriminate losing a required picture projection or changing the actual ordinary copy paths. Their5/7 difference is grounded in the complete trace, not a claim that two assemblies were reclassified as two copies. Preserve all other work/semantic gates. Root owns adoption, the exclusive test remediation lease, genuinely independent affected applied review and normal focused/full78 qualification. This report itself applies no patch and has no execution authority.

## Historical evidence and remaining gates

The historical run412 full-body pass remains genuine, as already established in pass2. The unchanged old test really passed with its old cell20 condition at that source composition. Current legitimate branch behavior is now independently explained from actual current operands and matched counters. Finding the single intervening source commit or rerunning the historical source is unnecessary to decide this bounded TEST-ONLY repair. Do not erase historical evidence, alter production to imitate its schedule or pretend the diagnostic is the repaired normal result. No historical full/native/regression/F286/final debt is waived.

Root's diagnostic2 HANDOVER/END record BUILD0, one catalogue entry, BODY101, with outer0 for completed diagnosis only. RESTORATION records exact return to the original Native and binding hashes. Thus normal source remains unchanged and no corrected test has yet passed. Evidence: .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/HANDOVER.md:3, .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/EXECUTION1/END.json:4, .claude/scratch/F-X298-Q2353-ordinary-diagnostic2-20261204/RESTORATION.json:3.

## Pins

Authenticated all seven source/evidence proposal manifest members. Manifest SHA-256d1b9236a64691026bb94d289f9a44c49e3777624272f7982f2677191797fa656. Actual BODY stdout3109335 bytes, SHA-256c289d41863e76c4a05895312b1b0822b478e7f8ace4264d619a1210751983f01. Original Native5607457 bytes SHA-2562ce1806b28389af30cedd921f47f7c9e6b14db305638e0a8e24fc5e3b21efeff. Original binding899843 bytes SHA-256e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9.

No Cargo, source mutation, artifact/target access, process, network or extra runtime probe occurred. END, review lease released.
