# F-X378 contract review pass 1

**Mode**: independent design contract review
**Verdict**: 0 defects, 0 smells, 0 nitpicks
**Recommendation**: contract ready for INT approval

Reviewed the entire sole plan `.claude/plans/F-X378-design.md`, SHA256 `5c72764ef54cae69baba43b2830e9b63d845bb20c5cb5e889266e4f1b21f79d3`, including the complete Q118 roster amendment and Q120 comment-map amendment. I did not author this plan. F378 remains pending in `docs/sprints/CURRENT_SPRINT.md:118` and `docs/sprints/BACKLOG.md:974`. The branch is sprint/s96.1 and the canonical working tree was clean before this report.

The four product pins in the plan match current canonical field.rs, document.rs, comments.rs and Python document.rs. This assessment applies the canonical workflow acceptance/composition requirements, design closure rules and risk routing. It assesses the proposed contract against source, not an executed admission or runtime outcome.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Contract assessment

The bounded selected-owner roster at `.claude/plans/F-X378-design.md:31` retains source StoryId, owning part, selected XML and applicable owned identity/context. It is available before pruning and excludes unrelated stories and excluded final section headers. Existing companion discovery at `crates/rdocx/src/field.rs:8164` currently returns anonymous XML, while pruning consumes it at `crates/rdocx/src/field.rs:7151`. The proposed private extension supplies the actual input F380 requires without making F378 implement header-only style/list repair. Q118 at `.claude/plans/F-X378-design.md:219` requires the LOCAL rows to inspect these real returned facts, including selection, exclusion and deduplication.

Actual note ownership already resolves through note_story and story_source_and_owner at `crates/rdocx/src/document.rs:41924`. Scoped extraction preserves its real compose/close/repeat/finish operations at `crates/rdocx/src/document.rs:41932`. Comment source ownership can be resolved from the relationship-owned part and matched physical story at `crates/rdocx/src/document.rs:41955`. The plan requires retaining those identities rather than reconstructing them from a copied destination name or numeric reference. Its source-backed execution and old first-cause requirements do not authorize substituting a model-only snapshot for those operations.

The phase contract at `.claude/plans/F-X378-design.md:43` preserves the existing mandatory prefix and completed allocations while appending newly selected work. The current order is concrete: prune and identity validation at `crates/rdocx/src/field.rs:5979`, styles at `crates/rdocx/src/field.rs:6005`, main relationships at `crates/rdocx/src/field.rs:6039`, comment relationships at `crates/rdocx/src/field.rs:6105`, notes at `crates/rdocx/src/field.rs:6183`, then related closure at `crates/rdocx/src/field.rs:6464`. The plan explicitly preserves authoritative definitions before pruning, prohibits a new effectful Source call merely to defer its error, and requires competing old/new failure controls. This is a constrained preparation/queue repair, not permission to reorder old errors or regenerate old IDs.

The existing defect boundary is accurately separated from its repair. Fresh copied stories receive their own maps at `crates/rdocx/src/field.rs:6817`, before the completed comment allocation at `crates/rdocx/src/field.rs:6861`. The current later map reaches main and notes at `crates/rdocx/src/field.rs:6872` and `crates/rdocx/src/field.rs:6881`. The final patching contract at `.claude/plans/F-X378-design.md:55` requires one final note/comment transformation on each actual transported owner while preserving F318 bookmark precedence. Existing equivalent-part selection at `crates/rdocx/src/field.rs:6515` and fresh-story classification at `crates/rdocx/src/field.rs:6582` justify the explicit no-edit reuse versus required-map fresh-copy distinction. Reused destination owners cannot be patched behind their existing users.

Q120's concrete FragmentCommentImport at `.claude/plans/F-X378-design.md:226` retains the maps from the existing single allocation loop. That loop currently creates both remap and paragraph_remap at `crates/rdocx/src/comments.rs:1223`, allocates in source-definition iteration order at `crates/rdocx/src/comments.rs:1227`, and uses the original paragraph spelling for ordinary copy and parent lookups at `crates/rdocx/src/comments.rs:1254` and `crates/rdocx/src/comments.rs:1271`. The proposed result preserves these lookups, order and values. Empty selection remains the existing early no-op at `crates/rdocx/src/comments.rs:1213`. The source_owner field denotes the comments-definition part. The separate main owner for implicit modern relationships is explicitly retained at `.claude/plans/F-X378-design.md:239`, rather than being replaced by that definition owner. Modern transport and its ambiguity policy remain F381.

The policy and consumer boundaries are concrete. Main relationships resolve from the actual main part at `crates/rdocx/src/field.rs:6029`, comments from their own part at `crates/rdocx/src/field.rs:6124`, and notes from their own part at `crates/rdocx/src/field.rs:6295`. Rich direct and descendant external refusals remain distinct at `crates/rdocx/src/field.rs:6049` and `crates/rdocx/src/field.rs:6473`. General full111 remains the actual guard at `crates/rdocx/src/field.rs:15987`. The plan does not adopt F374's prospective Native cardinality or modern policy. Template Some and None are actual distinct calls at `crates/rdocx/src/document.rs:54121` and `crates/rdocx/src/document.rs:54152`. Python insertion retains its own argument, candidate and publication path at `crates/rdocx-py/src/document.rs:14498` through `crates/rdocx-py/src/document.rs:14520`.

The exact LOCAL table at `.claude/plans/F-X378-design.md:128` contains32 named rows. It covers header/footer and both policies, newly selected/transitive companions, rich outputs/sections/regions, actual legacy/versioned/formatter and Source/Bytes paths, equivalent reuse versus forced copy, existing refusals, missing owners/edges, late allocation and competing first errors. Q118 and Q120 add conjunctive real roster/map observations within those rows. This qualifies concrete inputs for F374, F380 and F381 without pretending that their separate implementations or modern/header-formatting outcomes have passed. The planned tests distinguish setup failure from semantic RED and require saved/reopened physical ownership plus unchanged source/unrelated owners. Meaningful compiled mutations and affected existing controls remain required.

## Remaining gates and limits

This review supports INT contract approval only. No implementation, public admission, semantic RED, Source-path reachability, LOCAL result, provider completion, installed Python result or final acceptance was observed. All32 actual rows, exact Base qualification, source-restored sensitivity, scoped gates, independent clean implementation review and integrated provider ancestry remain pending. F374, F380 and F381 cannot start from this review alone. F380's header-only style/numbering repair and F381's selected modern metadata work remain distinct. Installed Python lifecycle, schema/Word, Source/resource, original related-story riders, immutable49 hash baselines and final sprint union remain due.

Only this report was written. No Source, plan, scratch, status or evidence was changed. No F348 worker, runtime or target was accessed. No scripts, probes, Cargo, policy suite, formatter, cleanup, commit or remediation was run. Review pass ended.
