# F-296, Collaboration identity and deterministic time policy

**Status**: approved
**Sprint**: S99
**Size**: M
**Depends on**: F-244, F-249, F-291, F-293

## Problem

`compare` and dated comments already accept explicit metadata, ordinary undated comments omit a date, core properties are caller-set, and the current native signing wrapper lets the OPC writer choose a signature timestamp. Collaboration authoring needs a single explicit identity and clock contract that reaches each intended metadata consumer.

## Spec reference

- HLD04, package core properties and deterministic fresh packages. HLD10, core properties and Word checked owner authority. HLD14, F-296.
- [Open XML SDK 3.0.1 package properties](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.packaging.ipackageproperties?view=openxml-3.0.1).

## Approach

Recommend immutable caller-owned `CollaborationContext::new(author: &str, initials: Option<&str>, timestamp: &str) -> Result<CollaborationContext>` with a Python `CollaborationContext(author: str, timestamp: str, *, initials: str | None = None)` constructor. Context requires a nonempty XML-valid author and a valid RFC 3339 timestamp. Normalize the instant once for fields that require UTC and preserve optional absence where the existing explicit undated APIs do. Propose additive `add_comment_with_context`, `add_story_comment_with_context`, `reply_to_with_context`, `compare_with_context`, `set_collaboration_metadata` and `sign_with_context`. The proposed native convenience methods are `add_comment_with_context(&mut self, range: RunRange, text: &str, context: &CollaborationContext) -> Result<i32>`, `add_story_comment_with_context(&mut self, range: StoryRunRange, text: &str, context: &CollaborationContext) -> Result<i32>`, `reply_to_with_context(&mut self, parent_id: i32, text: &str, context: &CollaborationContext) -> Result<i32>`, and `compare_with_context(&mut self, edited: &Document, options: &ComparisonOptions, context: &CollaborationContext) -> Result<Vec<ComparisonDiagnostic>>`. Python mirrors the explicit context and retains its existing compare keyword options and diagnostic representation. Propose `CollaborationContext::field_evaluation_context(&self, base: &FieldEvaluationContext) -> FieldEvaluationContext` to copy the caller's other field inputs and populate `now` using the supplied UTC instant. Supply it to `Document::evaluate_fields` or `update_fields`. Python should expose `CollaborationContext.field_now() -> datetime` so callers can pass that value to the existing `Document.update_fields(now=context.field_now()) -> int`. Supply UTC calendar components. Retain existing explicit `now` handling for old calls. Revision writers consume the same identity through their typed metadata adapters. `set_collaboration_metadata(&mut self, context: &CollaborationContext) -> Result<()>` sets creator/created only when absent, sets last-modified-by and modified to the supplied values, and leaves unrelated metadata intact. `sign_with_context(&mut self, key: &[u8], certificate: &[u8], context: &CollaborationContext) -> Result<SignatureReport>` supplies only the timestamp to the existing signer. Existing signature profile, provider, verification, certificate policy and randomness behavior stay in force. Qualification compares an established fixture signature path where the supported provider is reproducible, without requiring any change to cryptographic operation or entropy. Q-S99-03 approves explicit use of the shared context per operation. No document-wide default is introduced.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|------|--------------------------|-----------------------------------|---------------------------|
| Identity and time inputs | F-291/F-292 writers, F-293 comment/reply, F-295 comparison, concrete Python adapters | One validated author and timestamp convention, with per-operation explicit values retaining precedence | Read, publish, reopen and compare actual emitted author and date |
| Explicit metadata | CoreProperties, existing field formatting/evaluation and staged package serialization | Document metadata update is deliberate. Use supplied date for deterministic evaluation where the existing field accepts a date context. Preserve explicit imported values outside selected writes. | Update, field cache inspection, package core properties, ZIP entries and repeated bytes |
| Signing timestamp | Document and OPC signing wrappers supply explicit metadata to the established signer | Only capture of an external clock value changes for this entry point. Credential, scheme and verification rules remain existing library behavior. | Staged output inspection and verification with existing test credential |

## Behavior contracts and evidence

Draft source checkpoint `3e95ea98b`. Source-built local witnesses and exact Word acceptance evidence are planned.

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|----------------------|--------------------------------------|--------------------------------------|-----------------------------------------|
| Explicit values | `2026-12-19T12:00:00+02:00` and `2026-12-19T10:00:00Z` represent the same instant. Compare emitted UTC-only metadata in a single canonical UTC representation and preserve the existing stored-date conventions of each old API. `None` initials stay absent. Invalid timestamp/author refuses before mutation. | Existing `validate_revision_timestamp`, package properties and MS-DOCX `dateUtc` | `s99_explicit_collaboration_metadata_round_trips_identically` |
| Fields and package | Exercise generated properties and a date-derived field under different process locale and time settings. Existing unrelated metadata and credential fields remain unchanged. The signing metadata hook has explicit input and validates using existing signing behavior. | HLD04 deterministic package metadata and current signature and field APIs | `s99_deterministic_context_avoids_ambient_time_at_every_publisher` |

## Dependency readiness

F-244 and F-249 are done. F-291 and F-293 are pending and must complete their scoped provider checkpoints. F-295 is an affected consumer of the shared metadata contract and has no formal implementation dependence on F-296. Reconcile shared signature naming before approval. No standalone changes to cryptographic primitives or policies are required.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|----|----------------|---------------------------------|-----------|------------|--------------------------------|
| A296-1 | Same explicit identity and offset timestamp across revisions, comments, comparison and core metadata | Consistent author and instant, each existing explicit API keeps its behavior, invalid values are atomic | Word native writers and Python | s99_explicit_collaboration_metadata_round_trips_identically | Installed bindings and integrated byte equality |
| A296-2 | Repeated package generation and date-field evaluation under changed host clock/locale | Identical deterministic bytes and field output with the same explicit inputs | Field evaluation, properties and OPC writer | s99_deterministic_context_avoids_ambient_time_at_every_publisher | Deterministic native/Python package repeat |
| A296-3 | Existing signer invoked with explicit metadata using the established valid fixture | Emitted signature timestamp equals supplied instant and the same verification policy accepts the output | Existing OPC signer and verifier, native facade | s99_signing_uses_explicit_timestamp_with_existing_verification | Existing signing interoperability and deterministic metadata inspection |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|------|-------------------------|----------------------------------|------------------------------|
| C1 | Same explicit identity and offset timestamp across revisions, comments, comparison and core metadata | Consistent author and instant, each existing explicit API keeps its behavior, invalid values are atomic | Using the display author as the date context, or preserving unlike lexical inputs as distinct UTC instants. |
| C2 | Repeated package generation and date-field evaluation under changed host clock/locale | Identical deterministic bytes and field output with the same explicit inputs | Reading wall-clock or host locale during a deterministic package publication. |
| C3 | Existing signer invoked with explicit metadata using the established valid fixture | Emitted signature timestamp equals supplied instant and the same verification policy accepts the output | Changing signature verification behavior or taking a clock value after the explicit metadata was validated. |

## Rejected alternatives

A broad replacement of the checked story model would lose proven owner boundaries and increase the number of publication routes. Reuse the existing typed captions, positions, owner checks and package staging where they satisfy the acceptance rows.

## Test plan

| Timing | Category | Test | Asserts |
|--------|----------|------|---------|
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_explicit_collaboration_metadata_round_trips_identically --exact` | Consistent author and instant, each existing explicit API keeps its behavior, invalid values are atomic |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_deterministic_context_avoids_ambient_time_at_every_publisher --exact` | Identical deterministic bytes and field output with the same explicit inputs |
| Local scoped | regression | `cargo test -p rdocx --test regression_test -- s99_signing_uses_explicit_timestamp_with_existing_verification --exact` | Emitted signature timestamp equals supplied instant and the same verification policy accepts the output |
| Final sprint | regression | Applicable acceptance rows above, installed Python coverage and integrated workspace verification | Exact named outcomes and no unexplained deterministic output delta |

Backlog test gate is **regression**. Use the existing signer verification path and a source-built deterministic package fixture. Use distinct inputs to prove changes actually publish. Scoped RED/GREEN gates and a clean independent microscope establish local implementation readiness. No native gate is credited by a round trip through the implementation alone.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md` for the integrator to reconcile the capability row before recording delivery status.
- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

- Shared semantics, new published API, bindings and XML writer. Run installed typing/runtime, both WASM target checks, workspace publication dry run with archive size assertions, and identical supplied input across metadata and package consumers. Run the existing signing verification fixture using normal library behavior.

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
| Q-S99-03 | F-293 A293-2, F-295 A295-1/A295-3, F-296 A296-1 to A296-3 | Recommend an explicit reusable collaboration context passed per operation, retaining existing explicit and undated APIs. A document-wide opt-in default would reduce call-site arguments but adds persistent runtime state and needs precedence rules and clone/reopen lifetime decisions. | Answered by the user in the S99 consolidated design round: pass a reusable caller-owned context per operation. |
