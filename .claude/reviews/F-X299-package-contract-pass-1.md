# F-X299 package ownership contract review, pass 1

Independent source-only review. **0 defects, 0 smells, 0 nits within the bounded partial candidate.** This does not approve the complete F299 draft, a provider gate, a graph/index optimization, an API addition or any numerical result.

## Independence and custody

Cell (`cell_picture_review`) directly confirmed authorship of `/private/tmp/s961-f299-package-contract-closure-1/REPORT.md`, SHA256 `be68c75d51d3237208371cd6f19692c526e296fadf99f104ae3937c775aabf5b`. I did not author that closure packet. Scope authored the original batch-A draft, not this later packet.

MANIFEST.json SHA256 is `75eb630f001233605cbd56c6d91b051461b294315dbf3fd587e363d803b30d14`. Both listed members authenticated. All 12 SOURCE_PINS.json entries matched their exact recorded hashes and lengths at review. Canonical draft F299 remains the pinned draft `01877a8ca1451c0e620aa11841a6e9652440a1142d18fc0f57b9df51846eee37`.

No product import, parser, compiler, build, test, serialization, native action or measurement ran. No Git state, source, canonical plan or input packet was changed. Only this private review file was written.

## Findings

Defects: 0.

Smells: 0.

Nits: 0.

## Bounded candidate assessment

| Component | Source assessment |
|---|---|
| Compatible private storage | Presentation's package and media fields at `crates/rpptx/src/lib.rs:1196` are private. `Parsed` at 1259 is private and already retains genuine readback state. REPORT.md:35-54 proposes concrete Arc owners and immutable field-ID handles there, retaining public OpcPackage, ContentTypes and Relationships layouts/signatures. This is a viable private storage direction, subject to the stated mutation audit and actual compilation. |
| Existing payload sharing | `crates/oxml-opc/src/package.rs:69` already stores part payload Arcs. Relationship source bytes/items are already shared at `relationship.rs:145`, while `ContentTypesSource` at package.rs:39 owns XML and model values. MediaEntry at PPT lib.rs:2956 shares the actual package payload. REPORT.md:25-27 and 56 correctly separates these existing shared payloads from real metadata cloning. No deep-copy or constant-time staging claim is inferred. |
| Baseline immutability and detach | REPORT.md:50-54 keeps ingress reads and wraps successful actual values. Every reached mutable package/media access must detach the actual private owner, and Parsed.package must remain unmodified. Current `Parsed::same_bytes` at lib.rs:1330 uses exact stored names and actual payload allocation. `Parsed::slide` at 1354 additionally checks actual relationship items and notes/comments byte owners. The candidate preserves these substantive proofs rather than replacing them with outer package Arc equality. |
| Field-ID sharing | `Parsed::of` at lib.rs:1304 carries a vector only under the existing exact same_bytes predicate. A missing or changed entry invokes `part_field_identities(...).ok()?`. REPORT.md:54 preserves this scanner and omission behavior, the private `Option<&[String]>` consumer at 1322 and actual source allocation misses. The new Arc is storage for a prior successful result, not Field or Source authority. |
| Owned stage and reread | `staged_package` at lib.rs:5550 returns owned OpcPackage, and `reopen` at 8145 consumes one. Package `reread` at package.rs:337 also consumes the candidate and requires an unmodified read baseline. REPORT.md:58-62 explicitly retains the underlying package metadata clone required by these signatures. It does not accidentally propose passing an Arc as an owned package, mutate the baseline or claim this cost disappeared. |
| Publication and first errors | lib.rs:8109 forces checked owner XML even when modeled equality omits retained root attributes. `commit_candidate` at 9920 preserves signature invalidation before staging. Package `serialize` at 718 validates identities before metadata serialization, sorted parts and forbidden-character checks. REPORT.md:68-75 and 87-93 retains these independent orders and the debug whole-ZIP reference at lib.rs:8164. Shared record identity alone is not permission to skip them. |
| Picture transaction | Native `ShapesMut::add_picture` at lib.rs:23315 stages, validates the owner/group, appends, refreshes connectors and validates before replacement. `append_picture` at 12630 prepares package/media state before publication. Python's real fallback at `crates/rpptx-py/src/shape.rs:1898` creates its own candidate and prepares/publishes owners. REPORT.md:79-83 keeps public isolation and explicitly leaves narrower transaction closure open. It correctly rejects crossing crates through a private method without a separately approved public bridge. |
| Names, IDs and imported map states | Package getters/mutators use the deterministic stored-key selection at package.rs:902, which chooses the lexical minimum normalized alias. Relationship lookup at relationship.rs:622 selects the first exact vector ID. MediaNamer at `crates/oxml-media/src/lib.rs:14` and slide ID selection at PPT lib.rs:12545 have different policies. REPORT.md:93 and 109-113 retains these distinctions, current allocation/error positions, public ordinal semantics and captured binding authority. No stable-ID replacement for stale-handle authority is selected. |
| Borrowed master | Current `layout_and_master` at lib.rs:9498 returns a layout borrow plus a cloned master Result. REPORT.md:118-122 proposes a self-borrowed pair, preserves relationship resolution and existing MalformedPart construction, and clones only the stored error text on Err. The four current calls at 7179, 9428, 9429 and 9493 only need the master for inherited-transform reads. set_slide_layout prepares a separate staged clone before publishing at 9458. No returned borrow needs to cross mutation of its actual owner. This private signature is source-closed without asserting implementation or output proof. |
| Theme producer limit | The current themes vector starts empty at lib.rs:4180. Its inspected production consumers iterate dirty records at 5704 and 6120, with no populated ThemeRecord producer. REPORT.md:29 and 46 keeps a proposed shared themes representation unactivated and unclaimed, rather than inventing a positive work result. |

## What remains open

The partial result is accurately bounded by REPORT.md:9, 77, 103-105 and 141-145. Before implementation, A still needs the exact finite roster of every package/media mutable borrow and delegated write, plus actual refusal/held/source equivalence and clone/visit sensitivity. A private type choice alone does not prove all writes detach.

B's current full graph/readback path remains mandatory. Package identity validation is not XML-reference reachability, as the separate actual `validate_relationship_scope` at lib.rs:21728 demonstrates. The transient deletion-count direction at REPORT.md:101-103 remains conditional on same-selection proof for aliases, filename filters, target normalization, external modes, duplicate multiplicities and missing candidates. It is not a closed general delta validator. Any unproved case retains the old implementation without a new refusal.

C's allocation/address work remains unclosed. The borrow-only geometry candidate does not fulfill allocator bounds, slide ID/part sequence or captured-owner mapping. The existing debug CommitWork at lib.rs:43314 and the tracked issue403/389 carriers provide real scoped work observations, not all metadata allocation counts or ordinary release work budgets. Their source presence is not a current runtime pass.

Canonical F299:24-30 and 108-120 still requires complete A/B/C closure. The report does not silently satisfy that from A or the master loan. F295's actual provider remains required before claim. Original 403/389 protocols, final ordinary timing, schema/native/package/typing/WASM/hash and composed F286 memory/history obligations stay pending. The new Arc roots and first-write detaches carry real retained and peak costs, not inferred savings or a repair of F286's preserved failures.

No new API, persistent graph, epoch, cache authority, numerical cap, reschedule or story completion is approved. End of this bounded review pass.
