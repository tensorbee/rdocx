# F355 Body-control capture domains contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and provenance

Independent finite assessment of the q511/Root proposal at `.claude/plans/F-X355-design.md:538`, its accepted paragraph-domain context and the cited actual capture/map/control definitions. I authored adjacent F355 storage/temporal and F362 factoring work, but not this proposal. Those earlier contributions are not independently recertified here. This is source-fact and contract assessment, not a complete provider or implementation review.

Read the applicable current-design HANDOVER and progress before the new section and named Rust. The HANDOVER retains its historical source/status scope, while current progress and the sole plan supply later dispositions. Sole plan at read: SHA-256 `4f37dcce72362b9347c1ec66dda506e89899c0f8c78273bf70f5c4aa84be69c9`, 84707 bytes. Actual lower document.rs: `3863ab1f80ca34ac3a19b16a9f03ccac8cb0c6c3bfd6b80b2f95ea8e1e955235`, 1457326 bytes. Actual content_control.rs: `0e46878f7109c49bd14406d5a391407b5243b05d46f1054d86ee6ece0338d951`, 215821 bytes.

The report path was absent and untracked. Only this report was written. No source, plan, progress, shared/status record, runtime, Cargo, script, controller, process record, probe, target, held tree or stopped alias preparation was accessed or changed.

## Existing CURRENT mechanism

WordCaptureWindow already stores distinct output and current ranges plus a Weak publication collector. Its documented contract permits unequal lengths for the actual event-preserving trim(false) capture. It is not merely an equal-length copied-piece map. Source: `crates/rdocx-oxml/src/document.rs:506`.

Clipping retains an original window endpoint when that endpoint is selected. A newly interior endpoint must resolve through copied_boundary using the same collector and its current bounds. Conflicting images are rejected, and clipped start/end must remain ordered and within the containing current range. WordSourceMap::slice already applies this clipping. Sources: `crates/rdocx-oxml/src/document.rs:529`, `:614`, `:643` and `:896`.

The actual capture establishes a consumed window only under its real supported conditions: the existing map must match input length, trim settings permit windows, and the captured input interval must fit a containing publication piece or retained window. It clears the new capture's prior window list before deriving these specific relations. Sources: `crates/rdocx-oxml/src/document.rs:3489`, `:3505`, `:3511` and `:3521`.

The proposal correctly reuses this mechanism at `.claude/plans/F-X355-design.md:540`. It does not promise that every normalized nested boundary resolves. An interior endpoint without the required copied image remains unavailable, even though a whole consumed window exists. Conversely, unequal normalized lengths alone do not establish that a nested CURRENT envelope is unavailable. No redundant replacement-window design is needed for the cases this existing mechanism actually proves.

## ORIGINAL remains a separate relation

WordSourcePiece.original is an optional actual part/range, separate from publication CURRENT coordinates. The original_range implementation slices the selected map and requires every selected piece to have an Original relation, the same part and contiguous original ranges. Sources: `crates/rdocx-oxml/src/document.rs:379`, `:386` and `:1273`.

A new publication collector explicitly clears prior windows and establishes a new CURRENT coordinate domain. It does not create new Original membership. Source: `crates/rdocx-oxml/src/document.rs:982`.

Thus an independently proved current window does not authorize relabelling its endpoints as original package offsets. Fully contiguous copied Original pieces can prove their own envelope. Lexical normalization can instead leave a gap between those Original pieces while a consumed CURRENT envelope remains separately available. The proposal retains this conditional distinction at `.claude/plans/F-X355-design.md:542`. It claims neither universal Original failure nor universal transport success.

## Real capture and successful insertion boundaries

The actual cursor capture path requires both self.input and self.field_origins. Without either, it uses ordinary capture and returns no WordFieldInput. Later offset/map checks can likewise decline that optional handback while preserving the old capture path. Source: `crates/rdocx-oxml/src/document.rs:3472`. F355 birth observation alone therefore does not make the existing Field-origin channel available. The proposal expressly leaves the independent original-domain observation/transport seam open at `.claude/plans/F-X355-design.md:546`.

The Body reader captures the actual sdt, namespace-completes its raw buffer with its map, and passes those detached bytes into control parsing. Captured offsets are consequently not automatically original-part offsets. Sources: `crates/rdocx-oxml/src/document.rs:13939`, `:13963` and `:13976`.

For a successful nonempty paragraph, the control parser appends actual child maps under SdtContent(content.len()) and then inserts the corresponding paragraph. Empty paragraphs have their separate actual insertion branch. Sources: `crates/rdocx-oxml/src/content_control.rs:3257`, `:3263` and `:3268`. These are grounded proposed observation points, not a fabricated correspondence from parallel enumeration.

The outer control parser collects maps into pending storage, transfers them only after successful complete parsing, and returns None on its existing failure route. The Body reader uses RawXml when the typed control result is absent. At Body completion, successful pending child maps are handed back before the actual content items receive their Arc wrappers. Sources: `crates/rdocx-oxml/src/content_control.rs:2555`, `:2570`, `:2578`, and `crates/rdocx-oxml/src/document.rs:13990`, `:14072`, `:14075`.

The proposal's staged envelope/slot observation and deferred Some-only handback follow those real boundaries at `.claude/plans/F-X355-design.md:544`. It does not promote a successful inner paragraph followed by failed enclosing control into a typed positive. The pending observation representation and metadata failure policy are expressly not yet selected.

## Disposition and limits

No new defect, smell or nitpick is established. Existing CURRENT windows/clipping are genuine reusable plumbing. Distinct ORIGINAL authority, Field-independent observation transport, successful insertion/outer-Arc handback and current COW/emission association remain the precise unresolved joins. They are not supplied by map existence, equality or a typed local insertion alone.

The accepted domain trace still requires whole enclosing-control emission and does not silently classify the nested paragraph as Direct. The existing Direct/TableCell public target inventory does not yet express this additional route. Sources: `.claude/plans/F-X355-design.md:520`, `:528`, `:533` and `:546`.

Storage, new metadata error timing, public target/reader-row representation, checked copy/peak funding and full B1/B2 remain open. This assessment neither demands redundant capture machinery nor grants Source authority, runtime qualification, provider availability or formal acceptance. End review without remediation.
