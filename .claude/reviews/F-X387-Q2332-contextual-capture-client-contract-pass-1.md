# F-X387 Q2332 contextual capture client contract pass 1

Independent bounded contract review by Codex. Client author is a different agent. This pass changes no client or product code.

## Scope and identity

The reviewed preparation is `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2332-CONTEXTUAL-CAPTURE-CLIENT-PREPARATION1-20261204/`. Its HANDOVER was read first. References beginning `client/` below resolve to that directory.

The actual `positive.rs` is 20088 bytes and 383 lines, SHA256 `762a5a36cd6094d0ecb38dbc62ecaec35f66944148a6f6aa149b6061cae4849e`. All eight MANIFEST members match their recorded sizes and hashes. MANIFEST SHA256 is `22b7ca07bad68f45d695b5071f6ee684ef3a7e8fd0a44c233f92b006f093263a`. SOURCE.diff exactly equals the complete unified diff from positive.BEFORE.rs to positive.rs. The two original functions remain byte identical. The only original-body change is main's sequential additive calls, at client/SOURCE.diff:3 to 13.

Provider comparison is exclusively the immutable `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2326-LOWER-A-IMPLEMENTATION1-20261204/CHECKPOINT-LOWER-A-WIP1-20261204/SOURCE/`, after reading that checkpoint's HANDOVER. References beginning `A16/` resolve to this SOURCE directory. Relevant hashes are document.rs `007516a960e517ecda75508e6740f22226ac952f5594e208b072ec3ce6e1d75f`, text.rs `593bf61a313a03f0a8c49f602f399a397608357f0c4543c9aa1477cecdb755c8` and raw_xml.rs `cb02f378bd4aa3140a295d8cb65102f99277ba343b1ee07cf307c07fbb3a085e`. This is an unfinished implementation checkpoint, not a completed provider.

The governing contract is the sole `.claude/plans/F-X387-design.md`, including the additive protection/scope contract and Q2330 capture protocol. Later Q2335/Q2336 ordinary-call and test-location corrections do not change this client API contract. No moving worker source, target, compiler artifact or executable was inspected.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

## Contract checks

The 15 new public carrier types are used through concrete public fields and exhaustive variant patterns, without requiring descriptor equality or particular derives. The exact 66 FieldInputReadWork fields match the frozen definition in order, with no omitted field or wildcard. See client/positive.rs:102 to 150 and 248 to 383, and A16/crates/rdocx-oxml/src/text.rs:1977 to 2106 and 2746 onward.

The endpoint operands and returned lifetimes match the frozen public signatures. Actual fields are obtained from the returned document's public body/run members. The authored scope table is explicitly caller data, not Native ownership or physical provenance. Its literal input is exactly 205 bytes and its SHA256 matches the supplied array. All six opening/closing sites and the namespace value slice match the authored literal. Same-Arc selection tests transport identity only. Open and Invalid are explicitly enum callability coverage, not a claim of runtime refusal or complete context. See client/positive.rs:89 to 99 and 153 to 184, client/HANDOVER.md:17 to 19, A16/crates/rdocx-oxml/src/document.rs:15573 to 15605 and text.rs:2055 to 2106.

The old observed route exercises scope None. The selected route exercises scope Some. Foreign observation and authored Field checks exercise unavailable membership, without equating unavailable with empty. The reuse assertion follows sticky invalidation in the actual frozen attempt method. Error comparison preserves the old admission Result and proposes prefix counters before state/scope allocation. These are assertions awaiting a real run, not observed outcomes. See client/positive.rs:172 to 201, A16/crates/rdocx-oxml/src/text.rs:2982 to 3065 and 5690 to 5728, and document.rs:15557 to 15635. The malformed fixture's actual admission rejection and exact resulting prefix still require the planned body run.

The neutral client calls both old public capture signatures and the new substantive endpoint using separate identically configured readers. None/None compares old plain output/error and reader position. Selected Some compares the old mapped tuple/error and reader position. The callback stores only scalar attempt state, pairs each successful borrowed event with its real preceding attempt and pre-write output size, and permits one unpaired final attempt on reader failure. It retains neither event borrows nor XML payload. This matches the frozen single-loop callback frontier and contract Q2330. See client/positive.rs:205 to 245, A16/crates/oxml-core/src/raw_xml.rs:209 to 335, and `.claude/plans/F-X387-design.md:14323` onward.

The fixed BOM displacement is explicitly limited to the authored BOM fixture. The bounded cases include Empty, paired empty, text, comments, PI, CDATA, references, nesting failure, EOF and BOM. Expanded-empty, trim configuration and complete infrastructure verification remain separate obligations, expressly disclosed at client/HANDOVER.md:25. Their absence is not presented as full infrastructure qualification.

## Pending checks and disposition

Static client contract assessment is clean within this scope. This is not a whole-provider microscope or full semantic matrix review. Known unfinished A16 context acquisition and later ordinary-call/test-placement work are provider obligations, not independent client findings.

Execution remains UNREADY. REQUEST.json:2 to 3 explicitly denies readiness and authority. Its source, canonical, index, normal non-test rlib record, matching quick_xml dependency, native-link records, tools, owner, argv and actual receipts remain null at client/REQUEST.json:11 to 31. No compiler, Rust client, current rlib or body execution was run during this review.

The next authorized orchestration step is to reconcile this unchanged client against the actual completed immutable implementation and qualify genuine normal default-feature dependency/link records. Root can then finalize and separately authorize the bounded COMPILE followed by BODY method. Compile failure is setup evidence, not semantic evidence. The body must establish real provider selection, scope transport, reuse refusal, malformed admission prefix and old/new capture parity before any runtime claim. Native provenance, the complete provider matrix, maintained-client debt, API/HLD reconciliation and final SemVer gates remain independent.

END. Returned to the integrator without remediation or status changes.
