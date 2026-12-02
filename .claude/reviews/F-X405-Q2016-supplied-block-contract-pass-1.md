# F-X405, Q2016 supplied BuildingBlock contract, pass 1

**Reviewed**: The complete proposed Q2016 amendment in the sole F405 plan, lines24553 through24612, against the actual supplied-Body public roots, lower Source33 primitives, Native original-input helper and selected staging/comment continuations. Reviewer /root/f387_source81_review did not author the proposal or those implementations.

**Verdict**: 2 defects, 0 smells, 0 nitpicks.

## Authority and source

Read the Source63 HANDOVER first, canonical workflow and review instructions, complete proposal, Source33 HANDOVER and independent applied pass1, existing F405 HLD impact and relevant current callers. Confirmed work/f-x405-codex and F405 in-progress in both shared records. Authenticated the1772708-byte sole plan at7d2d669e6f44baa285fd8be615962a3508aa5a246d8d30a2bb4ad510f2745835 and current355 sources against the frozen Source63 inventory. Current Native Field and Document match8ba6bd4a and55ed0b53. This is a bounded changed-contract review, not Source63 test approval or whole-F405 acceptance.

## Defects

### D1, the relationship-free validator emits unaccounted namespace output, Q2021

`.claude/plans/F-X405-design.md:24594`
`crates/rdocx/src/building_block.rs:735`
`crates/rdocx/src/document.rs:17859`

The proposal preserves validate_relationship_free_body without a parent and describes it as a lexical checker rather than a funded XML writer. Actual building_block.rs736 first calls ordinary validate_fragment_block_content. That facade passes None to the common validator. At document.rs17875 the common algorithm emits a document/body wrapper, and at17897 it closes each actual child namespace through that same absent parent. These are real output producers, even though their output is subsequently used only for validation.

The relationship-free validator then independently constructs a w:body opening with both xmlns:w and xmlns:r at building_block.rs737 through742, appends actual content and closes the wrapper before its two old scans. Leaving this unchanged contradicts the proposed single inherited account and its explicit prohibition on selected None writers at plan24596. Body serialization and DocPart parsing under the parent do not pay for these later independent declarations or child closures.

Close the existing substantive validator with one mandatory borrowed capture operand and its sole actual caller at building_block.rs521. Use the already implemented validate_fragment_block_content_with_body_work at document.rs17863 at the same first validation position. Construct and use the relationship scan's actual opening through the existing paid namespace helper, with both original attributes in their old order. Preserve the original content, closing bytes, relationship/companion scans and old error ordering after each successful new accounting boundary. No forwarding facade, new public API, extra parse or dummy declaration is needed. Add both real validation wrappers and per-child closures to the caller/work/error and B4/B7 discriminator requirements.

### D2, the final HLD work list names three nonexistent files, Q2022

`.claude/plans/F-X405-design.md:24612`
`.claude/plans/F-X405-design.md:232`

The amendment says its HLD list remains the existing F405 list but substitutes04-data-model.md,10-rendering.md and12-performance.md. None exists in docs/hld. The governing HLD impact at232 through238 actually selects03-architecture.md,04-opc-and-packaging.md,10-bindings-spec.md,12-testing-strategy.md and14-development-backlog.md. Because completion consumes this exact work list, the substituted names make the proposed implementation obligation contradictory and unexecutable. Retain the actual existing five paths, with this cohort's stated current-intent ownership/error/work disclosure in their applicable sections. No new HLD file is selected.

## Other contract paths examined

The existing substantive field_body_work_in has exactly two current callers. The proposed final optional Body operand and internal visibility promotion identify both old None calls and both new supplied-Body Some consumers without a forwarding-only wrapper. The actual lower for_document_with_building_block_body and concrete Vec Body writer exist. Their preserved collector retains original held owners, slot order and identity dedup. The proposal correctly distinguishes actual source/compilation from its three still-unrun directed controls.

Replacement retains its stale-part guard before the explicitly new acquisition frontier, with stale ordinal still inside the old cloned candidate. Creation acquires before its first old Body write. The selected new frontier's possible precedence over unvisited old errors is disclosed. The literal replacement opening is actually used, preserves UTF8 priority and keeps attempted work even when the replacement is discarded. Glossary wrapper, typed reader, drawing/comment continuation and final reopen have concrete existing inherited callables. Final identity/equality checks and finish precede commit, with original/held custody and no generated-input funding. The existing comment-removal policy is preserved rather than broadened.

B1 through B7 name meaningful owner alias, healthy/refusal, old error, equal-body, discarded-opening, namespace work and mutation contrasts, subject to D1's missing producer coverage. No additional callable, public-surface, root-input, lifecycle or structural defect was found in this bounded proposal. Actual implementation, sensitivity kills, Source33 runtime, scoped/LOCAL, HLD, installed bindings, Word/schema/hash/resource/CI/SemVer and final gates remain pending.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Limits and return

Only this review record was written. No source, progress, plan, status, formatter, compiler, runtime, target, process probe or held-worktree operation occurred. The proposal remains unapproved pending remediation and independent reassessment. Review END.
