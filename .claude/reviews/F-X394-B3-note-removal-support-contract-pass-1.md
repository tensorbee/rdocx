# F-X394 B3 note-removal support contract pass 1

Independent bounded contract assessment of author393's B3 note-removal callable/evidence refinement. This is not whole-F394 approval, source permission, implementation microscope or runtime qualification. Only this review file was written.

## Evidence and scope

Read the B3 HANDOVER first, then the complete proposal and PINS, the readiness/reconciliation HANDOVERs, B1 handover, current sole draft and latest progress. Authenticated all eight input and two output pins. Product source was read from immutable Git epoch `4e0fa2a1267438f4c761822547af7f0c6f7ffe55`, rather than moving worker files.

The proposal is 12110 bytes, SHA256 `84e032ca244a5c5aaf9fd448d693b9c145739a8dd9dca4cb8f27a707aa393150`. Its HANDOVER is 2040 bytes, SHA256 `5ead6d7bd00f498ed1b3c33ba2e1610dc464e4a32f41c3e5f6a56453a46adfe5`. The sole draft input is 249537 bytes, SHA256 `464597e03fe2c95c289dd0bf446e7094b8bad3f440000659403568b85b3f8bb0`. Native document source is 5607457 bytes, SHA256 `2ce1806b28389af30cedd921f47f7c9e6b14db305638e0a8e24fc5e3b21efeff`. Comments source is 425949 bytes, SHA256 `4051e147049c23cd3c158615d24ee2ec1fde44ba6cb44f3e96e3f5cf6b4f1843`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Bounded assessment

The offered refinement can be incorporated as finite route accounting. It does not select a new optimization or claim a complete transaction bound. The concrete original/candidate/family distinctions are source-backed. `note_story` resolves actual relationships, parses Endnotes through the lower typed constructor, checks normal-note IDs, then calls original receiver story discovery before candidate creation. The Footnote branch uses the current model for that particular read. Existing relationship, ambiguity, discovery and cardinality errors therefore remain ahead of staging. See `crates/rdocx/src/document.rs:44882`, `crates/rdocx/src/document.rs:44911`, `crates/rdocx/src/document.rs:44932`, `crates/rdocx/src/document.rs:44948`, and `crates/rdocx/src/document.rs:45038` at the pinned epoch. The proposal preserves this distinction at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/B3-NOTE-REMOVAL-CALLABLE-SUPPORT1-20261204/PROPOSAL.md:15`.

Main serialization and owner discovery reached through `stories` are additional original-side work, not candidate flush credit. Actual source construction and owner fallback are visible at `crates/rdocx/src/document.rs:36425`, `crates/rdocx/src/document.rs:36540`, and `crates/rdocx/src/document.rs:36553`. The proposal does not replace them with an ID memo or claim their absence.

The reference-removal extent distinction is correct. The outer NsReader is offered the full main input, preserves event/attribute/decoder order and turns unsuccessful i32 conversion into no matching reference. A matching Started reference invokes a separate existing Reader over the suffix beginning at the actual event start, while an Empty reference uses the outer reader's current position. A successful helper consumes only through its matched end. The outer scan continues and all scans precede the actual copy/reverse drains. See `crates/rdocx/src/document.rs:19757`, `crates/rdocx/src/document.rs:19785`, `crates/rdocx/src/document.rs:19799`, `crates/rdocx/src/document.rs:19809`, and `crates/rdocx/src/document.rs:16176`. Proposal lines33,35 and47 explicitly preserve extra Reader work, offered versus consumed extents, overlap and original error/panic domain. No one-pass or disjoint-range assertion is introduced.

Source installation order and publication priority remain exact. Main installation precedes notes installation, reconciliation and prepare/reopen. Main installation may accept source-block reconstruction or reach a whole typed read, and its debug reference read/write work remains independently real. Footnote installation reparses the typed notes model, while the ordinary Endnote path reaches package assignment without minting typed-read success. Reopen must succeed before the receiver commit. See `crates/rdocx/src/document.rs:45060`, `crates/rdocx/src/document.rs:19354`, `crates/rdocx/src/document.rs:19385`, `crates/rdocx/src/document.rs:19464`, `crates/rdocx/src/document.rs:19488`, and `crates/rdocx/src/document.rs:33752`. Candidate partial effects on later failure are distinct from public receiver publication.

The exact `2+2*O` interpretation is limited to reached explicit flush call sites: initial candidate flush, final preparation flush and source/candidate flushes for each reached reconciliation owner. Main and optional glossary reconciliation use separate attempts, with short-circuit returns and later definition/graph/deletion work. See `crates/rdocx/src/document.rs:45042`, `crates/rdocx/src/document.rs:33717`, `crates/rdocx/src/comments.rs:5881`, `crates/rdocx/src/comments.rs:5896`, and `crates/rdocx/src/comments.rs:5907`. Proposal line51 excludes failed prefixes, internal serialization, original discovery, source installation and reopen from that formula. It is neither a complete-work ceiling nor an optimization acceptance rule.

The proposed observation seam is feasible as future private Native-module test instrumentation at the reached operations. It needs no lower cfgtest visibility or shipping API. It preserves the existing debug-only six-slot accessor, uses attempts before calls and outcomes after actual Results, distinguishes unknown observation from zero work, and discloses observation storage cost separately from release latency. See `crates/rdocx/src/document.rs:10467`, `crates/rdocx/src/document.rs:10485`, and proposal lines41 to49. No implemented observer, measured consumed extent on an unavailable failure, fresh receipt or successful body is inferred here. Exact instrumented source, failure-frontier coverage and independent assessment would remain necessary after a separate source grant.

The sorted raw-lexeme reader memo remains selected only for its existing tab numeric consumer. Reference-ID normalization/error behavior is separate. Persistent writer decimals, whole-block storage and writer bridges remain unselected. Proposal line37 agrees with `.claude/plans/F-X394-design.md:61`, `.claude/plans/F-X394-design.md:2779`, and `.claude/plans/F-X394-design.md:2859`. This assessment does not turn the prior conditional B1 leaf payload into a selected complete emitter.

## Remaining whole-F394 gates

The bounded support does not close B1 complete live-effect/emission separation, B2 same-entry cold typed/host custody and first-edit eligibility, broader B3 structural/raw/section/transaction fan-out and block-receipt storage/lookup, B4 full independent semantic/error/output reference agreement and actual-site bounds, or the public few-ms threshold and genuine ordinary measurements. Formal F298 LOCAL completion and integrated provider applicability remain separate claim obligations. All A1 to A14, full supplied inputs and original after-only/after-writer controls, complete Field/bookmark/tab domain, actual source implementation and independent microscopes, HLD/risk/hash49, Word/schema, installed API/package/three-host SemVer, RSS/resource and final sprint gates remain pending. These limits are explicit at proposal line59 and `.claude/plans/F-X394-design.md:2833` through the existing final B1 clarification. No passing runtime, source grant, story status or whole-plan approval follows.

END independent bounded contract pass. No remediation phase was entered.
