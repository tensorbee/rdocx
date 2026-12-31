# F-302, Embedded objects, icons, and alternative-format parts

**Status**: completed
**Sprint**: S100
**Size**: M
**Depends on**: F-236, F-255, F-297

## Problem

`Document::embedded_content`, `extract_embedded_content`, `replace_embedded_content` and `remove_embedded_content` are established in `crates/rdocx/src/embedded.rs`. Word needs staged insertion for safe opaque packages, icons, linked references and alternative-format parts.

## Spec reference

- `docs/hld/14-development-backlog.md`, F-302 acceptance and test gate.
- `docs/hld/04-opc-and-packaging.md`, package ownership, reachability and embedded transactions.

## Approach

Separate the run-level and block-level placements. Introduce
`Document::insert_attachment_at(&mut self, &StoryRunPosition,
AttachmentOptions) -> Result<AttachmentRef>` for an inert embedded object
or inert linked-object reference and optional image icon. Author the object
at a valid run boundary using the checked owner transaction.

An alternative-format part is a block child. Introduce
`Document::insert_alternative_format_after(&mut self, &ContentLocation,
AlternativeFormatOptions) -> Result<AttachmentRef>`. In Python the block
argument is a checked `StoryItem`. In WASM it is an enumerated
`WasmStoryParagraph` on a legal owner. Insert the authored block after
that direct child. Reject inline insertion, an unsupported owner, and
paragraphs inside unsupported wrappers. The Open XML SDK 3.0.1 schema projection lists body, comment, docPartBody,
endnote, footnote, footer, header, table cell and text box content as
possible parents. Cover each parent reached by the public story model.
Glossary docPartBody lacks a public story owner on this base. Record that
provider gap and keep imported markup intact. The ISO remarks list omits
text box content. The native preflight below establishes that pinned
Word for Mac consumes the qualified HTML chunk in both modeled text-box
branches. Set an internal `aFChunk` relationship on
the physical owner. Accept bounded, benign text or HTML bytes up to 4 MiB
on this new route. Probe a one-byte-over-limit rejection with no mutation.
See the [SDK parent inventory](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.linq.w.altchunk?view=openxml-3.0.1)
and [AltChunk relationship contract](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.altchunk?view=openxml-3.0.1).

Bind each returned reference to its physical part and relationship
identity. Extract or replace bytes only for internal content, with the
same content kind and owner. A link supplies metadata, never a byte
resource. An icon can remain reachable from a second object. Stage
override and relationship removal and prune only the newly unreachable
targets. All specimens are inert, including the HTML or plain-text
alternative-format samples. Executable, signature-specific and active
control work is outside the story's ordinary implementation.

## Consumer map

| Entry points and outputs | Owning contract |
|--------------------------|-----------------|
| Native Word attachment authoring, embedded-content inspection and removal, package graph and icon layout | Checked story and part context. Compare author, save, reopen and render when applicable. |

## Behavior contracts and evidence

The cited native entry points and HLD define the existing caller behavior.
Each fixture exercises the actual public route. Native differential evidence
is due with exact Word producer, source and artifact identities.
The public signatures and authoring placements are defined below.

## Binding contract

| Surface | Public contract |
|---------|-----------------------|
| Python | `Document.insert_attachment_at(position: StoryRunPosition, attachment: AttachmentOptions) -> AttachmentRef` with safe typed embedded bytes and inert link metadata. Expose approved extract, replace and remove on the owner-bound reference. |
| WASM | `WasmDocument.insertAttachmentAt(position: WasmStoryRunPosition, attachment: WasmAttachmentOptions): WasmAttachmentRef` for the same run-level variants. Expose extract as `Uint8Array`. Keep all operations in memory. A linked value identifies an external target for preservation without resolving it. |

Use the F-297 checked story position contract in both bindings. Use the
same Rust transaction from native, Python and WASM. Test positions from a
different document or an old generation and verify that an invalid input
leaves the serialized DOCX unchanged. The options and mutation contract below apply to both bindings.

Expose `insert_alternative_format_after(item, options)` in Python
and `insertAlternativeFormatAfter(paragraph, options)` in WASM. Resolve
an exact direct block boundary. Both return an owner-scoped attachment
reference, and replacement remains limited to the same inert content kind.

### Payloads, inventory and mutation

Use `AttachmentOptions::Embedded { data, filename, content_type, icon }`
and `AttachmentOptions::Linked { target, display_name, icon }`.
The icon is optional embedded image bytes and a media filename. An empty
payload, filename or target fails before publication. The internal route
stores bytes as an opaque package with its declared XLSX content type.
The workbook and passive Excel link forms match the in-scope Word receipts.
The linked route writes an external relationship and retains the target as
metadata. It takes no bytes and performs no network lookup.
For raw text and HTML use `AlternativeFormatOptions { format, data }`
with `Text` or `Html` and a nonempty bounded byte array. Encode UTF-8 text
and HTML as supplied, refusing invalid UTF-8. The API preserves the exact
payload for the consuming application. Native Word acceptance uses a
complete HTML document with a UTF-8 charset declaration. Library round-trip
checks also cover raw HTML fragments.

Add `Document::attachments(&self) -> Result<Vec<AttachmentRef>>`,
`extract_attachment(&self, &AttachmentRef) -> Result<Vec<u8>>`,
`replace_attachment(&mut self, &AttachmentRef, &[u8]) -> Result<AttachmentRef>`
and `remove_attachment(&mut self, &AttachmentRef) -> Result<()>`.
Python exposes these names with bytes, a tuple for inventory, and
`None` for successful removal. WASM exposes `attachments`,
`extractAttachment`, `replaceAttachment` and `removeAttachment`
with class arrays, `Uint8Array`, a fresh handle after replacement,
and void for removal. Inventory resolves IDs and content types on the
owning part and reports the target form, optional icon and byte length
for internal content. Preserve unsupported imported objects through
ordinary save. Keep F-236 executable inventory and signatures under
their existing API. These new inert operations do not modify signature
records or run active payloads.

Admit direct run owners from the shared location provider where
`w:object` is a legal run child. Use the checked block variant for
`w:altChunk` only under the named block owners. Preserve unrelated
wrapper bytes and use the exact direct-child discriminator rather than
an outer matching ancestor. Reject an icon or body XML identity belonging
to another snapshot. A linked entry is removable and inspectable,
and extract or byte replacement returns a kind error. An identical
internal byte replacement keeps the original relationship and target
and returns the current occurrence. A changed target shared by another
occurrence is isolated in the candidate.

### Native alternative-format placement preflight

Word for Mac 16.118.1 (16.118.26121929) opened two synthetic controls
with a benign HTML marker. After saving, the body marker remained a
body paragraph. The text-box marker appeared in both native
compatibility branches and remained inside `w:txbxContent`.
Word consumed the chunk element, relationship, part and content-type
override in both cases. Before Word consumes the chunk, the library's
round-trip gate compares the original stored bytes. This preflight
establishes the native owner and import behavior. It does not exercise
the new authoring API.

| Local fixture under `target/s100-word-reference/` | Input SHA-256 | Word resave SHA-256 |
|----------------------------------------------------|---------------|--------------------|
| `s100-altchunk-body-input.docx` | `72f35d95f2aae9ac7dbb4720cab3138fa8350b585184ec2a36de60d4d10699e6` | `f8b5f398b515940a760a2675297f155456ae7a3c072c087e242fc24530ad7370` |
| `s100-altchunk-textbox-input.docx` | `31ccc92c737cce449146fd24546f0d783fa4e65805759c3907438d15976b07d0` | `e53f091e90fc3dfe0dd300d71b2c0c9b96c5772b7d89102b7da786e7264945bd` |

## Dependency readiness

F-236 and F-255 are done. Preserve the callable existing extraction, replacement and removal contracts for already published safe content.

F-297 provides the checked WASM position API. Its verified implementation
checkpoint is required before this binding consumer starts.

## Acceptance criteria

| ID | Input | Expected observation | Consumers | Local test | Final evidence |
|----|-------|----------------------|-----------|------------|----------------|
| A1 | Two benign attachments with disjoint owner relationships and one shared icon | Reopen and extract identical content bytes from the selected owner | Named native paths | `word_attach_inert_package_retains_bytes` | Backlog gate |
| A2 | Remove one of two objects referencing the same icon | Remove only unreachable parts, relationships and content-type overrides | Named native paths | `word_remove_attachment_preserves_shared_icon` | Backlog gate |
| A3 | Bounded text or HTML fixture beside an inert external link | Retain the reviewed part metadata and link representation. Reject out-of-scope inputs atomically | Named native paths | `word_alternative_format_and_link_metadata_boundary` | Backlog gate |
| A4 | Equivalent inert alternative-format input at a legal block boundary and a run boundary | Write one block-level altChunk and owner relationship for the legal placement. Refuse the run boundary without adding a part. | Native and Python/WASM block insertion | `word_alternative_format_stays_at_block_boundary` | Native reopen and ownership comparison |
| A-B1 | Equivalent authored input across Rust, Python and WASM | For benign bytes and two shared icon owners, verify Python and JS both preserve exact contents through reopen and remove only unreachable parts. Invalid positions and payload variants must leave the document unchanged. | Native API, installed Python and WASM public exports | Scoped binding contract tests | Integrated wheel, npm and native comparison gates |

## Test matrix

| Case | Acceptance | Expected | Wrong behavior rejected |
|------|------------|----------|-------------------------|
| C1 | A1 | Reopen and extract identical content bytes from the selected owner | Using relationship ID without its owner or rewriting opaque content |
| C2 | A2 | Remove only unreachable parts, relationships and content-type overrides | Deleting a reachable icon or leaving orphan payload after final removal |
| C3 | A3 | Retain the reviewed part metadata and link representation. Reject out-of-scope inputs atomically | Materializing a linked body or conflating the two relationship modes |

| C4 | A4 | Only supported block placement succeeds | Inserting altChunk into w:r or a paragraph text position |
| C-B1 | A-B1 | Rust, Python and WASM reopen with the same owning story and object content | Serializing all objects to the body or accepting invalid binding inputs |

## Test plan

Scoped RED and GREEN cases

- `word_attach_inert_package_retains_bytes` in the existing `rdocx` `regression_test` suite.
- `word_remove_attachment_preserves_shared_icon` in the existing `rdocx` `regression_test` suite.
- `word_alternative_format_stays_at_block_boundary` in the existing `rdocx` `regression_test` suite.
- `word_alternative_format_and_link_metadata_boundary` in the existing `rdocx` `regression_test` suite.
- `word_attachment_preview_chooses_stable_existing_media` checks byte-identical publication when several previews match.
- `word_attachment_retired_refs_stay_stale_after_equivalent_edits` covers removal and reinsertion for both run objects and blocks, replacement and restoration, and continued use of the unaffected occurrence.
- `word_attachment_shared_edge_edits_retire_only_shifted_ordinals` covers removal and isolation from a shared edge with byte-identical blocks, exact physical positions, and current references before the edit or on independent edges.

Round-trip. Each supported safe object retains exact bytes and ownership and removal leaves no orphan relationship or content-type override.

Prepare scoped local evidence before any dependency consumer starts.
Native oracle results and the full workspace gate remain integrated.

Include public-call regressions in the existing Python and WASM test entry
points. Validate the installed wheel and stubs, the Node and browser package
exports, and the same reopened DOCX structure across native and both bindings.
The integrated gate covers `cargo check -p rdocx-wasm --target wasm32-unknown-unknown`,
`wasm-pack test --node crates/rdocx-wasm`, and the existing npm package and
installed wheel validation.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md`, capability row DOCX-069.
- `docs/hld/10-bindings-spec.md`
- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/08-rendering-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

At the first completion record, reconcile its capability row and the
expected active-owner inventory in the existing
`test_every_incomplete_modern_docx_row_has_one_live_owner` policy test.
Record the actual implementation coverage. Keep final native and
package evidence pending until its real observations pass. Run that
policy assertion and the closed-classification evidence assertion at
the affected source and metadata boundaries.

Public API, opaque source bytes, XML story placement and multi-part cleanup. Exercise benign owner isolation, shared dependency reachability and package inventory across save and reopen.

The WASM class inventory in `scripts/sprint_workflow.py` includes the new
exports and the existing package contract verifier checks them.

The binding scope earns the WASM and PyO3 rider. Exercise the existing
full workspace binding exclusions and verify both package surfaces through
their own installed artifact gates.

The additive public API also earns package dry-run and archive size
checks on the integrated sprint. The installed artifacts exercise the
same authored, reopened and projected content as the native checks.

## Hash harness

Existing render fixtures are unchanged. New icon cases stay scoped to the story gate.

## Local provider checkpoint

Integrated source `45b9564ce` preserves the reviewed ordinary
attachment provider. Independent Pass 5 reported zero findings.
Focused native, installed Python and npm, and browser checks verified
physical owner identities, serialized payloads and shared preview
reachability, stale references, and the direct block boundary.

Word reopened the actual authored package and showed the workbook
preview, passive link metadata, and complete HTML. It retained the
selected workbook and preview bytes and materialized the HTML block in
the body. The exact wheel and browser package receipts are recorded by
SHA-256 `804bd13e487d184932208c282e7819d147383691880a0cac33ae3846fa95fddf`.

This scoped checkpoint completes the layout provider dependency. Final
integrated workspace, native, deterministic output, browser and package
qualification remain pending.

## Implementation checklist

- [x] Confirm the entry point signatures, preserve existing caller behavior, and freeze accepted owner placements.
- [x] Add named scoped regressions for successful cases and refusal without partial writes.
- [x] Record native evidence obligations for the integrated gate.

## Decisions

- Q-S100-01, answered by the maintainer. Include new Python and WASM
  bindings for S100 Word authoring. F-X438 remains a native raster
  qualification story and F-X593 remains a CI policy story.

## Open questions

The exact-byte and reachability checks passed. The integrated Word and
installed binding checks verified physical ownership and payload bytes.
