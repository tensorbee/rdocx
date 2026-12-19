# F-294, Permission ranges and protection integration

**Status**: completed
**Sprint**: S99
**Size**: M
**Depends on**: F-275, F-289

## Problem

`comments.rs` reads `StoryRangeKind::Permission` as paired markers and already provides `Document::add_story_permission_range`. That writer accepts any nonempty XML-valid group, the reader refuses imported starts that specify both principals, and the move path reconstructs the start from editor and group without retaining optional attributes. `Document::set_document_protection` already writes protection settings. This story adds a schema-checked authoring route, preserves qualified imported markers through their lifecycle and verifies composition with the existing Word form and protection surface.

## Spec reference

- HLD10, range marker retention under Paragraph.text and Word checked XML owner authority. HLD14, F-294.
- [Word implementation note §17.13.7.2](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/25f91d19-68a2-4190-8611-2d804a821d10), [SDK 3.0.1 PermEnd](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.permend?view=openxml-3.0.1) and [DocumentProtection](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.documentprotection?view=openxml-3.0.1).

## Approach

Propose `Document::add_permission_range(&mut self, range: StoryRunRange, editor: Option<&str>, group: Option<&str>) -> Result<i32>`. Python mirrors existing checked range arguments with `editor: str | None = None`, `group: str | None = None`, returning `int`. Exactly one principal is required for authoring. The added method validates the group against the [WordprocessingML editor group enumeration](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.rangepermissioneditinggroupvalues?view=openxml-3.0.1) before invoking the existing checked staging path. Preserve the established public `add_story_permission_range` signatures and their arbitrary XML-valid group behavior. Reuse the existing checked `story_ranges`, `move_story_range` and `remove_story_range` operations for qualified permission pairs. The ranges are Word editing metadata. The existing protection settings and form methods define the enforcement mode that Word applies.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|------|--------------------------|-----------------------------------|---------------------------|
| Permission pair | add_permission_range, story_ranges, move_story_range, remove_story_range, Python and Paragraph.text | Pair ID, order, XML namespace and actual physical story | Add, move, remove, replace text, save and reopen |
| Settings and forms | Existing DocumentProtection and form-field APIs, Word protected editor | Existing settings select enforcement. Word applies the existing form and range policies | Before/after protected opening and editable-area checks |

## Behavior contracts and evidence

Draft source checkpoint `3e95ea98b`. Claim Base `6cd12e4ab2c95d7915ecb86d7cc6cfa984cc55ab`. The reviewed worker source and HLD diff is SHA-256 `ebf0a3c25a2ccea64c098b2cebc1d0c9d689ca1ceb04b6404f869fd28b6fc9e0`.

Word 16.115.3 build 26112915 opened both synthetic enforcement controls without repair. Under read-only enforcement, Word blocked typing in the ordinary paragraph and allowed typing inside the `everyone` range. Its saved package retains the range pair and enforcement setting, with text `LockedSample` and `RangexSample`. SHA-256 `6fd2839f01183b8a5f568900c8b95e708211f327482013728aeff20e424849fe`.

Under forms enforcement, targeting either ordinary text or the `everyone` range left both unchanged and directed typing into the legacy form text field. Targeting the field directly also edited it. Word retained both permission markers and the forms enforcement setting. SHA-256 `05b0f0b20b8f42ef256ed2c9034bc9fdf05a3da35a238a4fa85a12c92f59b72d`. Word regenerated the paired IDs on both saves.

Word opened three library-authored packages without repair. The read-only `everyone` control blocked its ordinary paragraph, accepted a keystroke in the range and preserved the legacy field. Word output SHA-256 `fe853fc353e3c6c916a79a7f33affbf98a4f0358c83b76b33d9bb8df0a95ef53`. The forms control directed attempts on both ordinary and range text into the legacy field and allowed direct field editing. Word output SHA-256 `af2a9eaa1cb9e9385004345adc3268e1df638127692bacb34246cccd582b1a16`. Word denied range editing by the nonmatching named principal without changing the package. Input and output SHA-256 `c74f16faa2cd91b1a01be7fbb5300331b7093bb9daa8f987df236336818c9ad3`. A separate synthetic start with both the nonmatching editor and `everyone` remained locked, in agreement with the documented named-editor precedence. Input SHA-256 `c7d8f7eee4cd524fc28fde7326aa25bccb5ccda99c5d3ba7cd816217a5033d1f`. The applicable protection settings, pairs and form field survived each test. The reviewed worker source regenerated each of the three library-authored Word input packages byte for byte. Their SHA-256 values are `9f8c7b3d21324d73778d4ec09bc714344515a1a449fd1f00223be045ba0c7697` for read-only everyone, `459a6484afe3f875233e40da7db9d8a00aaae393ec8a4859e26b0efa8bdcc252` for forms everyone and `c74f16faa2cd91b1a01be7fbb5300331b7093bb9daa8f987df236336818c9ad3` for read-only named. Open XML SDK 3.0.1 reported zero errors for these exact inputs against Office 2019 and 2021.

The paragraph replacement gate compares the emitted checked endpoints with the source before publishing a paragraph containing a qualified permission marker. It retains compatible nesting and rejects changes to the complete checked endpoint sequence. Exact cases cover two permissions, mixed bookmarks or comments, peer endpoints with far ends in another paragraph, and empty and nonempty replacements. The source-bound installed and native controls and the final integration gate are recorded separately.

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|----------------------|--------------------------------------|--------------------------------------|-----------------------------------------|
| New versus imported principals | Emit one `w:ed` or one supported canonical `w:edGrp` on `w:permStart`. `w:permEnd` repeats the ID. Word gives `ed` precedence when both attributes exist. Read both imported attributes and preserve them and optional column and range metadata during checked moves. Refuse zero or two supplied principals, bad XML text, unknown groups passed to the schema-checked writer and unmatched or cross-owner endpoints before mutation. Retain a compatibility control through the existing writer. | MS-OI29500 §17.13.7.2 and SDK PermEnd | `s99_permission_ranges_validate_principals_and_pair_owners` |
| Protection composition | Read-preserve existing enforcement and settings on an unrelated range edit, including their original credential-related metadata. Qualify read-only/edit-exception and forms documents separately under pinned Word, with a declared editable region and an adjacent ordinary region. | SDK DocumentProtection and existing form acceptance | `s99_permission_ranges_preserve_protection_and_form_settings` |

## Dependency readiness

F-275 and F-289 are done. This story has no in-sprint provider. Bounded native Word editable-area behavior was observed on the pinned inputs above. Integrated acceptance remains due.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|----|----------------|---------------------------------|-----------|------------|--------------------------------|
| A294-1 | Named editor and supported group in direct and nested ranges, plus crossed or mismatched endpoints | Exactly paired ID and correct authoring scope, refusal publishes nothing | Native and Python checked range APIs | s99_permission_ranges_validate_principals_and_pair_owners | Word-reopened protected authoring controls |
| A294-2 | Protected read-only and form-filling documents with an editable range and adjacent controls | Word reopens without repair and the applicable edit surface matches declared ranges and form policy | Existing settings and form controls, Word | s99_permission_ranges_preserve_protection_and_form_settings | Pinned Word editing and permission probe |
| A294-3 | Imported dual principal and optional metadata, move/remove/Paragraph.text replacement | Read and preserve original principal payload, no orphan starts or ends | Story ranges, checked mutation and XML | s99_permission_pairs_survive_checked_lifecycle_edits | Round trip and installed bindings |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|------|-------------------------|----------------------------------|------------------------------|
| C1 | Named editor and supported group in direct and nested ranges, plus crossed or mismatched endpoints | Exactly paired ID and correct authoring scope, refusal publishes nothing | Silently accepting a missing principal, a mismatched paired ID or an endpoint in a different owner. |
| C2 | Protected read-only and form-filling documents with an editable range and adjacent controls | Word reopens without repair and the applicable edit surface matches declared ranges and form policy | Treating field authoring or a permission marker as authority to change protection settings. |
| C3 | Imported dual principal and optional metadata, move/remove/Paragraph.text replacement | Read and preserve original principal payload, no orphan starts or ends | Dropping an imported optional attribute when moving a valid pair or leaving one marker behind. |

## Rejected alternatives

A broad replacement of the checked story model would lose proven owner boundaries and increase the number of publication routes. Reuse the existing typed captions, positions, owner checks and package staging where they satisfy the acceptance rows.

## Test plan

| Timing | Category | Test | Asserts |
|--------|----------|------|---------|
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_permission_ranges_validate_principals_and_pair_owners --exact` | Exactly paired ID and correct authoring scope, refusal publishes nothing |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_permission_ranges_preserve_protection_and_form_settings --exact` | Word reopens without repair and the applicable edit surface matches declared ranges and form policy |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_permission_pairs_survive_checked_lifecycle_edits --exact` | Read and preserve original principal payload, no orphan starts or ends |
| Final sprint | differential | Applicable acceptance rows above, installed Python coverage and integrated workspace verification | Exact named outcomes and no unexplained deterministic output delta |

Backlog test gate is **differential**. Word 16.115.3 build 26112915. Create independent native Word captures, retain input and output SHA-256, native build and operation settings, and inspect initial and resolved state. The bounded native captures are retained above. The integrated workspace and oracle union remains due. Scoped RED/GREEN gates and a clean independent microscope establish local implementation readiness. No native gate is credited by a round trip through the implementation alone.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md` for the integrator to reconcile the capability row before recording delivery status.
- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

- Public API, PyO3 and XML creation or relocation. Run installed runtime and typing, both WASM target checks, and workspace publication dry run with archive size assertions. Check qualified XML order, unchanged opaque subtree bytes and existing parent/owner refusals.
- External oracle, shared semantics and scope. Capture the pinned native controls, compare the accepted and original observations across named consumers, and check valid and invalid related-story ownership before and after authoring.

## Hash harness

Expect all existing deterministic harness entries to remain unchanged. Record intentional effects only if an existing fixture exercises the revised behavior and the exact difference is reviewed before recording a baseline.

## Implementation checklist

- [x] Reconcile the approved signatures, supported XML owners, and provider boundaries against the integrated Base.
- [x] Run the named local RED/GREEN regressions across native and installed Python callers where exposed.
- [x] Update the listed HLD sections, pass scoped verification and obtain independent microscope review.
- [ ] Retain the individual final acceptance evidence and verify the integrated sprint.

## Open questions

No material product decision is open. The integrator owns the HLD02 capability row and final workspace qualification.
