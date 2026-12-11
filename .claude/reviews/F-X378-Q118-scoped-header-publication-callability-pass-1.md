# F-X378 Q118 scoped header publication callability, pass 1

Independent investigator: Codex agent `/root/f378_none_origin_review`, 2026-11-27. Bounded read-only static investigation of an existing private B publication path. No new defect, smell or nitpick is reported. No Cargo, native fixture, helper, product diagnostic, Source operation or resource witness ran. This report is not a whole-feature review, implementation approval or runtime acceptance.

## Source boundary

Canonical Native document source inspected was SHA256 `b128429f7dfafbcf39b737f9dff8aa1fb1cc31527ae30928d07596bcf6efe136`. The same existing publisher/setter bodies are present in the immutable F378 remediation snapshot `../rdocx-s961-f-x378-codex/.claude/scratch/F-X378-Q118-native-policy-remediation1-20261127/document.rs.fixed`, SHA256 `85c186e57c48867371df4fdf35017629fd0c0063808607c9a90a28980ee2e3ea`. D below denotes that fixed snapshot. F denotes the corresponding immutable `field.rs.fixed`, SHA256 `4dc6922fcc0e6e3f3ec6e04d6687d53150a3467e31aa5b18c8085b5618b33288`.

The worker template source providing actual evaluation access was SHA256 `21f0b0681bdf0e9467ea48dc6cd18a4e9905a8618b53d02712015ee81a8a3cc4`. Lower `crates/rdocx-oxml/src/document.rs` was `2d372a2fdb1fb93e2d50e8d7c7560a3ba3259cfa844373f50039804b7da356db`. These are source facts, not qualification of the evolving final B implementation.

## Existing concrete handoff

A's ordinary copied header may have no produced Source. F`:9318` copies actual part bytes through package.set_part, and A's later transformed story output at F`:7045` also uses direct package publication. The checked program publisher at D`:55841` requires the current owning part's retained or original Source before composing its replacement. Missing A Source therefore prevents that particular handoff. It does not prove no legitimate B publisher exists.

The existing generic full-part publisher at D`:56279` has this actual signature:

```rust
pub(crate) fn template_publish_scalar_source<'frozen>(
    &mut self,
    part: &str,
    original: &[u8],
    source: rdocx_oxml::document::ScopedWordSource,
    operation: &mut rdocx_oxml::document::ScopedWordOperation<'frozen>,
    lineage: &crate::template::TemplateWordLineage<'frozen>,
    sources: &mut TemplateMainSources,
) -> Result<()>;
```

Despite the scalar name and chart error wording, this implementation has no chart-only type branch or scalar-only payload parser. Its nonmain path checks the actual current package part against `original`, repeats the supplied genuine produced Source, finishes that actual retained copy, then calls the existing substantive `set_story_source_xml_in` at D`:18919`. For an actual header/footer, that setter's generic related-part branch installs the complete bytes at D`:19070`, then binds the produced Source to the actual newly installed package Arc through `put_related_source` at D`:19083`.

It does not call `take_related_source` to acquire an A header Source. The comment at D`:56288` explicitly distinguishes publication-precondition equality from input origin. The supplied `original` can therefore be the actual A destination's complete current bytes, while the supplied B Source is independently produced from the retained genuine original input and the required B edit set. Equality or a part name cannot supply that Source's authority.

The method already has a real generic part-output consumer in worker `crates/rdocx/src/template.rs:2795`, publishing actual full-part raw-textbox edits. This is an existing substantive private publisher, not an absent helper, proposed public API or new forwarding wrapper.

## Actual caller operands

Worker `crates/rdocx/src/template.rs:1005` defines TemplateEvaluation with these existing crate-visible fields:

```rust
pub(crate) operation: ScopedWordOperation<'data>,
pub(crate) lineage: TemplateWordLineage<'data>,
pub(crate) sources: TemplateMainSources,
```

The existing importer already holds its actual mutable evaluation through `template.as_mut()`. After ending original-owner/edit-building borrows, its B caller can pass the same evaluation's disjoint `&mut evaluation.operation`, `&evaluation.lineage` and `&mut evaluation.sources` directly to the existing method. No new accessor, wrapper, public parameter or operation owner is required by these declared types. The method's frozen lifetime matches the actual operation and lineage lifetime. Actual final source must still compile and establish all synchronous borrow/owner lifetimes.

## Required B provenance and geometry

The genuine B output must come from the retained ORIGINAL same-operation Source, not from A bytes treated as a new input. Existing lower `compose_sources` at `crates/rdocx-oxml/src/document.rs:7497` consumes actual Source slices and actual generated replacement pieces. Its assembly checks source identity/ranges, and its reached admission, publication reservation and materialization remain real work. `check_source` at `:7777` rejects another operation. `finish_source` at `:8625` transports only an actual Source of that operation. No equality, requested filename, raw Vec, model serializer or copied Arc can create original authority.

The actual B producer must use a complete related-part frame. The retained owner's range/scope, closed owner XML and full original part Source have different possible coordinate frames. Namespace closure can insert bytes. Original-key final edits must be derived/rebased against the exact full original Source they address, retain checked nonoverlap and include the actual A-completed identity/relationship/marker results. A generic setter does not repair coordinates, infer those maps or justify replaying A's producers. Prefix/suffix/root declarations and unmodelled payload must survive the genuine full-part composition.

The actual target must be a checked header/footer part owned by this operation's imported reference. Existing A copy metadata includes source/destination part_map, fresh-copy decision and allocated relationship at F`:6701` onward. B must retain that actual correspondence and exact A current-part precondition. An existing host part reused by A stays immutable. If the required B transformation changes such a part, the approved fresh-copy and narrowly owned parent-reference repoint must occur before publishing into the fresh owned target. Matching rId, name or bytes cannot authorize replacing a host user's part.

The publisher itself does not validate Header root kind, current StoryId, safe-reuse ownership or parent-reference geometry. Those are actual caller prerequisites supplied by the original physical owner records and checked copy/relationship correspondence. Lower XML admission and successful publication are not substitutes for those semantic facts. A note publisher cannot be used as a header publisher merely because its signature transports Source.

## Conditional stop and evidence limits

A real new-owner B transformation may compose from the original Source and use this publisher after the complete actual A prefix. Its new composition, repeat/finish, storage lifetimes and current-part publication consume the same operation and existing budgets. Preserve the real no-new-B path without an empty additional producer/publication pass. Do not replay an A producer just to recover its Source, renew input roles or increase quotas/credits.

This route removes the requirement for an A-produced header Source. It still requires an actual retained ORIGINAL header SourceSome with the correct same-operation provenance. If that genuine original Source is unavailable, the affected scoped path remains pending. The destination byte guard cannot manufacture it. No new refusal is selected or approved by this investigation.

Static defining callability is established for this existing private handshake, conditional on the actual source/root/target/coordinate and ownership premises above. It does not establish final Rust borrow success, budget sufficiency, Native fixture admission, semantic RED/GREEN, a SourceReady claim, all-consumer correctness or full Q118 completion. Direct deciding observations, full32, T0/F341, S-NONE, scoped/microscope/HLD/integration and final sprint gates remain unchanged.

Only this assigned report was written and prose-checked. No source, tests, plan, scratch, status or Git mutation occurred. END releases the canonical report-only lease and returns control to INT for the existing Q118 contract and implementation.
