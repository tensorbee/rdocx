# F-X345 shared F349 Field display contract pass 1

Defects: **0**. Smells: **0**. Nitpicks: **0**.

## Disposition and independence

The proposed amendment is coherent as the bounded consuming-request contract for the approved F349 private policy. It identifies callable current APIs for owner selection, retains exact fallback and accounts for projection costs. Accept this contract direction for Root disposition. Actual F349 helper availability/completion, F358 provider contract and required F345 representative composition remain outstanding. No implementation, runtime, provider completion or full consumer approval follows.

I did not author this Model-authored amendment. Earlier focused F349 assessments and adjacent F358 source/contract authorship are disclosed as comparison work only. This pass does not independently reapprove my adjacent work or recertify the provider implementation, its historical executions or F358 B4.

## Authentication

Read HANDOVER first, complete APPEND and the governing before/after sections, exact diffs, PROOF and PINS. Authenticated all eight members and manifest SHA-256 `0be4c908095ac5cc305a2eb7353f983fe98f04c93b0168de2ade7a7f30a054cd`. BEFORE is `3b4fa46eca5185b27c5e1b0d082306511c196f640176ca5009b90858f0ebe8b3`, AFTER is `7b16eb8a791354a31f8d3f1f92595252641ca5c439a15cc82233fe19762c17ca`. Independently verified AFTER equals the complete BEFORE plus exact APPEND, and both directional unified diffs reproduce those images.

All 14 retained input pins match. Current canonical F345 equals BEFORE, current HLD14 retains its pinned bytes and F349 remains the approved `2c8b131a` contract. Q446's actual dependency header and HLD14 work-list selection, plus Q447's punctuation, remain exact. The interrupted older fefab-based records are not the patch input or apply-ready authority. The report path was absent and untracked. Only this report was written, with no source/live/target or execution access.

## Callability and policy factoring

The exact `pub(crate) fn prepare_field_display(field: &Field) -> Option<Field>` is approved in `.claude/plans/F-X349-design.md:76`, not implemented in current emitter.rs. Its location in emitter.rs is callable from Markdown in the same crate without another public Field getter, module or carrier. The amendment correctly distinguishes that concrete future provider call from present availability at `.claude/scratch/F-X345-shared-field-display-current-base-contract-20261121/APPEND.md:7` through `:13`.

The shared policy retains the approved checked cached-tree prewalk/depth256, one explicit root clone after preflight, current cached-result postorder, conditional refresh preserving parent override, normalization and original effective-display checks. It does not replace the algorithm with F345-specific selection or use F358's effectful mutation protocol as an exporter reader. See `.claude/plans/F-X349-design.md:80` through `:85` and reviewed APPEND.md:15 through :23.

Keeping the Option<Field> signature while performing ordered/nonordered step4 once at the consuming boundary is constructible with current APIs. `cached_result_owner_projection` returns an owned Option<CT_P>, whose accepted paths can be consumed while that local paragraph remains live. Nonordered runs are borrowed only from the still-owned prepared Field and only under the approved semantic-authority check. No borrowed temporary or stored_ordered_result shortcut is needed. See `crates/rdocx-oxml/src/text.rs:6670`, `:6711` and `:7331`, F349 plan:83, and reviewed APPEND.md:21 through :23. An owner-projection failure still triggers the approved original fallback. The amendment does not require validation projection followed by a second render projection or a new returned carrier.

## Typed Ruby, marks, code and fallback

Current canonical Markdown has distinct stored-segment lookahead, an outer-code early return and a Field rendering branch. The amendment identifies all three actual policy points instead of fixing ordinary output while leaving lookahead or code stale. See `crates/rdocx-html/src/markdown.rs:1018`, `:1058`, `:1074` and `:1152`, and reviewed APPEND.md:23 through :29. The current HTML Field consumer at `crates/rdocx-html/src/emitter.rs:345` remains F349's shared-policy responsibility.

On authoritative content, structural dispatch borrows the actual current Ruby base and annotation under F358's proposed getters. It preserves accepted content order, inherited marks, explicit child overrides, Field boundaries and F337 code boundaries. In outer code, the reading form remains raw before code-span escaping. It does not pass escaped Markdown through code handling or flatten source kinds. Field children inside Ruby use the same shared current selection. Reference helpers use that same visible current reading form and actual request bounds. See reviewed APPEND.md:25 through :29. Public String returns and diagnostic behavior remain unchanged.

Fallback is exactly original `effective_display_field_segments`, whose actual API supplies nested current semantic segments and properties. It is not stored cache display or the failed clone. Current parent override and literal-kind loss remain authoritative, including literal U+2011 in code. See `crates/rdocx-oxml/src/text.rs:8433`, F349 plan:85 and reviewed APPEND.md:31. This is the already specified optional-preparation fallback, not a newly swallowed exporter Result.

The mandatory valid-typed condition remains hard. A scalar override may legitimately suppress superseded Ruby annotation, while an admitted typed Ruby required by A1/A4/A6 must actually survive preparation/projection and reach structural rendering. Falling back for that valid fixture is failed qualification, not an allowed unsupported label or a reason to alter its literal/raw level. See reviewed APPEND.md:17, :33 and :47. Base-only semantic equality alone is explicitly insufficient to establish annotation preservation.

## Cost, ownership and readiness limits

The amendment counts real prewalks, tree visits, root clone, normalization buffers and the existing ordered projection's own staged Field/paragraph copies. Actual `cached_result_owner_projection` admits the Field and paragraph, may stage a clone and uses Arc::unwrap_or_clone before semantic projection. It is therefore correct not to infer one total allocation from one explicit helper root clone. See `crates/rdocx-oxml/src/text.rs:6674` through `:6713` and reviewed APPEND.md:37. Separate lookahead/render requests can repeat real work. No global memo, zero-copy claim or asserted linear improvement is introduced.

Failure effects remain confined to independently owned export candidates, with held live owners unchanged. Existing allocation/panic behavior is not replaced by a global recoverable OOM rule. No Source operation, role, allowance, publication permission, parser/save/reparse or writer warmup supplies this reader route. F345's two product/test files remain markdown.rs and the existing Native regression entrypoint. Shared emitter.rs and HTML provider changes remain F349-owned, with any actual extra file/signature requirement returned for scope reconciliation. See reviewed APPEND.md:39 through :41.

F349 approved design does not count as completed provider code. The actual dependency is present alongside F337/F358, and F349 has no F345 completion prerequisite. Required current valid-state composition and actual provider contracts precede consumer approval, while genuine completed providers/integrated ancestry precede claim. All A1-A8, ordinary/code/reference/source-kind/marks/container/override/ordered/current-edit/reopen/held/invalid-fallback controls, both readers and final riders remain due. See reviewed APPEND.md:45 through :49. No new defect is manufactured from these acknowledged pending implementation and acceptance obligations.

Review ended after this report. No source, plan, scratch, status, compiler, test or other file was changed.
