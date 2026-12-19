# F-293, Complete comments and modern comment metadata

**Status**: approved
**Sprint**: S99
**Size**: L
**Depends on**: F-275, F-291

## Problem

`comments.rs` exposes dated story comments, replies and resolution over a typed comment body and `comments_extended.rs`. S99 must qualify physical owners for new anchors and carry connected people, comment IDs and modern extension records through publication and unrelated story editing.

## Spec reference

- HLD10, Word checked XML owner authority. HLD12, Checked Word comment anchor projections and Whole-story comment ownership and glossary transfer. HLD14, F-293.
- [SDK 3.0.1 CommentEx](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.office2013.word.commentex?view=openxml-3.0.1) and [MS-DOCX CT_CommentExtensible §2.10.3.1](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/a7b57225-42e5-43e7-8d98-d90eabf3ca25) and [CT_Person §2.5.3.5](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-docx/decfeb01-8545-446a-974d-be3c5656ed85).

## Approach

Retain `Document::add_story_comment_with_date(&mut self, range: StoryRunRange, author: &str, initials: Option<&str>, text: &str, date: Option<&str>) -> Result<i32>`. Python routes `Document.add_comment(range: RunRange | StoryRunRange, *, author: str, text: str, initials: str | None = None, date: str | None = None) -> int` through those native entry points. Apply Q-S99-05 before publishing any new direct anchor inside a text box, header, footer, or footnote. Return a checked error without changing package bytes or allocating an ID. Existing header, footer and footnote authoring calls change behavior under this decision. Preserve imported anchors, threads and metadata through read and unrelated edit lifecycles. An existing thread may be resolved without rewriting its anchor or moved to a supported checked destination. Keep `reply_to_with_initials(&mut self, parent_id: i32, author: &str, initials: Option<&str>, text: &str, date: Option<&str>) -> Result<i32>` and `resolve_comment(&mut self, id: i32, resolved: bool) -> Result<bool>`.

Propose `set_comment_person(&mut self, id: i32, provider_id: &str, user_id: &str) -> Result<()>` and `comment_person(&self, id: i32) -> Result<Option<(String, String)>>`, with corresponding `Document` binding methods returning `None` or `tuple[str, str]`. New assignments require a nonempty XML-valid provider/user pair, and an exact duplicate is a no-op. Missing imported presence information returns `None`. The supplied comment ID resolves its Annotation Author. A Word people record joins through that author string, so every comment with the same author receives the same identity. If that author already has a different supplied identity or an ambiguous imported people mapping, refuse the assignment atomically and preserve the existing records. New threads emit the modern Word metadata graph by default. Existing untouched legacy imports retain their original representation. Author identity supplied by the caller populates the corresponding people entry. An operation with a display author alone preserves that exact name and supplies no invented provider or user ID. Q-S99-03 owns later F-296 convenience defaults.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|------|--------------------------|-----------------------------------|---------------------------|
| Anchor graph | add_story_comment_with_date, reply, move_comment, story_ranges, comment_anchor_snapshots, Python anchor APIs | Physical run and relationship ownership, existing special handling for valid crossing reply ranges | Create, move, unrelated edit, save, reopen |
| Identity and extensions | CommentEx resolved/reply links, people, durable ID and extensible records, Python getters | Integer legacy ID, last paragraph ID and durable ID are distinct joins. Preserve unknown value and namespace | Write, reopen, reply, resolve and reread |

## Behavior contracts and evidence

Draft source checkpoint `3e95ea98b`. Source-built local witnesses and exact Word acceptance evidence are planned.

Word 16.115.3 build 26112915 authored one body comment and a same-author reply in a local synthetic document. After resolving the thread, Word saved `comments.xml`, `commentsExtended.xml`, `commentsIds.xml`, `commentsExtensible.xml` and `people.xml`. Both `commentEx` entries marked done. The reply's parent field matched the root paragraph ID, the two durable IDs matched their extensible entries, and one people record carried the shared author and presence. The body stored the root start, reply start, root end and reference, then reply end and reference. SHA-256 `09c3c8edd04de6405eb1ea94707351b5a413279344114037ee469a80485e9e91`. Related-story and library-authored reopen evidence remain due.

An installed Python control from the integrated F-291 source created and resolved one root comment with one same-author reply. On reopen, the reply retained its parent and the root alone was marked resolved. The package contained `comments.xml` and `commentsExtended.xml`. SHA-256 `d9cbe617103d2d59891f8a211f835918387ab7103679386241c21c332880b92b`. This observation precedes the F-293 claim and supplements its named Base and implementation gates.

With the text inside a DrawingML text box selected, Word disabled New Comment. It opened two independent preauthored controls without repair, each with a body comment and a direct text-box comment. The legacy and modern controls each showed only the body thread. After an unrelated body edit, each Word save retained the body anchor and comment while removing the text-box anchor, reference and thread. Legacy input and output SHA-256 values are `0f5c3c3f97dec83f8f64cd5bcc19156368e1ff98ecc13c5781934d5701bd424e` and `94ce4914f4b0e489b55df3839ba626bf21a09864a694ba796b983d2fef8e84de`. Modern input and output SHA-256 values are `9eedb8a58d7eee4ba722253b43b28969c3b3622c9acd8b1fb568adebe9bf83ff` and `5993f85e1e769cb67851c5122040584f479a0a81543a641cffa0e7bc3521a98c`. These observations informed the direct text-box policy approved in Q-S99-05.

Word disabled New Comment with text selected in a header, a footer or a footnote. It authored a paired comment in an ordinary body table cell, with the three markers inside that cell. SHA-256 `17b4bf7d967b00d8390850c101a50688338b47d8179d95c91cb4c03c6f13564f`. A modern package with controls in those three related parts and the table cell opened without repair and showed only the table-cell thread. Word saved an unrelated body edit, keeping the table-cell anchor and thread and removing the three related-part anchors and threads. Input and output SHA-256 values are `8e934eac62340740467e60dc4f9bfa36e5fb5e130bb433a6a7384b3ad3e325fc` and `ba94d4cc8bc0f61815526fd52cde8bd3126e5e63359d72a87450bff925398718`. The updated Q-S99-05 covers these four qualified placements.

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|----------------------|--------------------------------------|--------------------------------------|-----------------------------------------|
| Anchors | Use half-open checked run boundaries for new anchors in the body and ordinary body table cells, retaining existing behavior for owners outside Q-S99-05. Match `w:commentRangeStart`, end and reference at the physical owner. Refuse new anchors in the four excluded placements. Retain original markup and metadata for their imported anchors, and preserve existing legacy point, orphan and reply reads. | Existing comments.rs, SDK marker schema and Q-S99-05 Word controls | `s99_comment_threads_reopen_in_each_physical_owner` |
| Extension graph | `commentEx` identifies each comment's last paragraph and resolves parent by last paragraph ID. Modern comment ID joins paragraph ID to durable ID, and `commentExtensible` uses that durable ID. Date UTC projection preserves the timestamp instant. People records join by the exact Annotation Author separately from the paragraph and durable ID joins. Optional presence details supply provider and user IDs. Opaque extensions survive unrelated edits. | SDK CommentEx and MS-DOCX CT_CommentExtensible | `s99_modern_comment_joins_preserve_legacy_and_opaque_records` |

## Dependency readiness

F-275 is done. F-291's expanded provider scope must pass its checked owner and staged-publication checkpoint before this story starts. Pinned Word evidence establishes the restrictions adopted in Q-S99-05. The remaining library-authored graph comparison stays separate from local round-trip checks.

The sprint approves a local dependency-prefix gate for the provider contract. All named scoped cases must demonstrate actual RED and GREEN on their intended paths, pass scoped verification and independent microscope, and continue to pass any affected integrated reconciliation before the provider is recorded complete. Native Word and integrated final gates remain due.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|----|----------------|---------------------------------|-----------|------------|--------------------------------|
| A293-1 | Body and ordinary table-cell threads, plus new anchor attempts and imported threads in a header, footer, footnote and text box | Authored pairs and replies reopen in supported placements. New anchors in the four excluded owners refuse atomically. Imported pairs, references and modern or legacy data survive unrelated rdocx edits. | Native comments, projections and Python | s99_comment_threads_reopen_in_each_physical_owner | Word-produced body and table-cell anchors and observed excluded-owner behavior |
| A293-2 | Two distinct author names, two comments sharing one author, dated replies, resolved thread and opaque extension | Stable supplied identities per author, identical people lookup for the shared author, atomic refusal of a conflicting identity, qualified paragraph and durable ID joins, correct UTC time, opaque bytes preserved | Comments, people/extensions, Python getter | s99_modern_comment_joins_preserve_legacy_and_opaque_records | Word-produced extension profile and installed typing |
| A293-3 | Legacy, missing, ambiguous, crossing reply and unrepresentable anchor cases | Legacy and valid reply reads preserved, invalid publication refuses atomically | Comment snapshots and range consumers | s99_comment_publication_rejects_ambiguous_owner_or_identity | Reviewed native local checkpoint plus integrated reopen |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|------|-------------------------|----------------------------------|------------------------------|
| C1 | Supported body and table-cell creation, plus imported and new-anchor controls for each of the four excluded placements | Correct physical pair and thread graph. Refusal retains package bytes, and existing imported anchors survive unrelated edits. | Moving a related-story anchor to the body, removing an imported thread, or accepting new markup that Word drops. |
| C2 | Two distinct author names, two comments sharing one author, dated replies, resolved thread and opaque extension | Stable supplied identities per author, identical people lookup for the shared author, atomic refusal of a conflicting identity, qualified paragraph and durable ID joins, correct UTC time, opaque bytes preserved | Using the legacy comment ID to represent the people mapping per thread, or using author text in a paragraph or durable-ID join. |
| C3 | Legacy, missing, ambiguous, crossing reply and unrepresentable anchor cases | Legacy and valid reply reads preserved, invalid publication refuses atomically | Normalizing untouched legacy parts or partially publishing an ambiguous reply or orphan. |

## Rejected alternatives

A broad replacement of the checked story model would lose proven owner boundaries and increase the number of publication routes. Reuse the existing typed captions, positions, owner checks and package staging where they satisfy the acceptance rows.

## Test plan

| Timing | Category | Test | Asserts |
|--------|----------|------|---------|
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_comment_threads_reopen_in_each_physical_owner --exact` | One correct physical anchor/reference pair, full reply graph and state after reopen |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_modern_comment_joins_preserve_legacy_and_opaque_records --exact` | Stable supplied identities per author, identical people lookup for the shared author, atomic refusal of a conflicting identity, qualified paragraph and durable ID joins, correct UTC time, opaque bytes preserved |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_comment_publication_rejects_ambiguous_owner_or_identity --exact` | Legacy and valid reply reads preserved, invalid publication refuses atomically |
| Final sprint | round-trip | Applicable acceptance rows above, installed Python coverage and integrated workspace verification | Exact named outcomes and no unexplained deterministic output delta |

Backlog test gate is **round-trip**. Word 16.115.3 build 26112915. Create independent native Word captures, retain input and output SHA-256, native build and operation settings, and inspect initial and resolved state. These captures are pending. Scoped RED/GREEN gates and a clean independent microscope establish local implementation readiness. No native gate is credited by a round trip through the implementation alone.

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

- [ ] Reconcile the approved signatures, supported XML owners, and provider boundaries against the integrated Base.
- [ ] Run the named local RED/GREEN regressions across native and installed Python callers where exposed.
- [ ] Update the listed HLD sections, pass scoped verification and obtain independent microscope review.
- [ ] Retain the individual final acceptance evidence and verify the integrated sprint.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|----|--------------------------|-----------------------------|--------------------------|
| Q-S99-02 | F-293 A293-1 to A293-3 | Recommend emitting the complete modern graph for newly authored threads through the existing comment API, while leaving untouched imported legacy threads in their original representation. An explicit modern-authoring opt-in would retain the existing emitted package profile for clients that require it, but adds a call-site choice. | Answered by the user in the S99 consolidated design round: emit modern metadata for newly authored comments by default. Preserve untouched imported legacy threads. |
| Q-S99-05 | F-293 A293-1 and A293-3 | Word kept the body-table control and removed the preauthored text-box, header, footer and footnote controls on save. | Answered by the user in both the original text-box question and the expanded four-owner question. Refuse new direct anchors in the four named placements and preserve imported comments. Existing header, footer and footnote authoring behavior changes. |
| Q-S99-03 | F-293 A293-2, F-295 A295-1/A295-3, F-296 A296-1 to A296-3 | Recommend an explicit reusable collaboration context passed per operation, retaining existing explicit and undated APIs. A document-wide opt-in default would reduce call-site arguments but adds persistent runtime state and needs precedence rules and clone/reopen lifetime decisions. | Answered by the user in the S99 consolidated design round: pass a reusable caller-owned context per operation. |
