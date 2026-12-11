# F355 birth capture producer contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Independent finite assessment of q511/Root's Read-input birth capture producer proposal and F353's final reconciliation paragraph. I did not author either proposal. Prior F355 capture-domain reviews and adjacent F353/F362/F346 work are disclosed context, not independently recertified here. This pass assesses algorithm and contract coherence, not an implementation or runtime.

Read applicable F355 current-design HANDOVER/progress, the new proposal, Q430/Q436 policies and the actual named core/lower definitions. At read the sole F355 plan is 99707 bytes, SHA-256 `048c043b9d03770f7f802605647dd15ed6680d407360933efb70fda0da75c317`. F353 is `52c497cffc5f6641844bf7269a670e4844d20b333cc51bab084a74304d237bcd`. Actual core raw_xml.rs is 27308 bytes, `e603414b12f4ec2eadacd92684b01618cb18c3daa3f675ea55a11f06eaa02a76`.

## Four inputs and independent results

The proposed core function has four explicit inputs: actual slice Reader, opening event, optional legacy input/opening view and required birth input/opening view. Its three outputs are captured bytes, the old optional legacy transcript, and an independent birth Result containing an optional consumed window and copied-piece transcript. All public components are existing standard/core types. Sources: `.claude/plans/F-X355-design.md:635` through `:655`.

The domains are correctly separated. Birth refers to the supplied read input. It does not imply operation Original membership, an older package-part range or Source permission. The actual existing begin/position proof requires the backing pointer, remaining suffix length, opening range and checked logical/BOM displacement. Equal bytes cannot replace those checks. Sources: `crates/oxml-core/src/raw_xml.rs:40`, `:49`, `:60` and `.claude/plans/F-X355-design.md:659`.

Legacy and birth views may independently succeed or decline geometry. A legacy None cannot disable a separately proved birth view, and birth None or Pending cannot replace the old legacy output. The actual Field-origin-dependent cursor channel remains separate, rather than becoming a prerequisite for requesting birth observation. Source: `.claude/plans/F-X355-design.md:655`, `:657`, `:659` and actual `crates/rdocx-oxml/src/document.rs:3472`.

## Shared event projection and old behavior

Current capture_element_in owns one Writer and one event loop. It validates mapped event projection before the existing Writer match, preserves GeneralRef, and retains its old EOF and error returns. Sources: `crates/oxml-core/src/raw_xml.rs:206` through `:321`.

Existing record handles Text with at most one copied interval, End with at most two around normalized closing whitespace, DocType with at most two, ordinary supported lexical events with one and EOF with none. Sources: `crates/oxml-core/src/raw_xml.rs:98`, `:130`, `:151` and `:168`. This supports factoring a substantive per-event calculation into fixed two-piece stack storage, followed by the independent collectors. It does not require another capture loop or payload buffer.

The 2E unmerged-piece bound per channel includes the opening event. It bounds possible rows, not total capacity, parse complexity, copied payload or peak memory. Different validated views can perform two projections against the same already-read event. The proposal explicitly counts those costs at `.claude/plans/F-X355-design.md:671`.

Legacy Vec growth stays infallible under its actual current convention at `crates/oxml-core/src/raw_xml.rs:83`. The new birth collector alone uses checked count/width/growth and fallible reservation. Failure stops only disposable birth growth, preserves its first Allocation/Size and cannot later become geometry None. Source: `.claude/plans/F-X355-design.md:661`.

Every old read/write Err remains outer and wins over birth Pending. Existing capture may return bytes on incomplete EOF at `crates/oxml-core/src/raw_xml.rs:315`, but that cannot produce a completed birth window. The proposal retains this distinction rather than tightening old capture acceptance at `.claude/plans/F-X355-design.md:663`. No universal recoverable-allocation claim is made for old semantic capture or legacy storage.

## Namespace transport and successful consumer policy

The actual namespace-completion producer writes its rebuilt opening and then copies raw[end..] at `crates/rdocx-oxml/src/text.rs:31057`. Observing that real suffix, or the unchanged identity branch, supplies a concrete transport relation. It does not make newly inserted namespace declarations Original. The proposal requires the paragraph envelope to fit wholly within that suffix and to resolve through actual monotonic copied boundary images. Missing/conflicting endpoints remain unavailable. Source: `.claude/plans/F-X355-design.md:665`.

The existing control parser stages maps locally and transfers them only after complete successful parsing at `crates/rdocx-oxml/src/content_control.rs:2555`, `:2570` and `:2578`. Successful paragraph insertion supplies the real SdtContent slot at `:3263`. The Body reader's None path remains RawXml, and the successful child receives its actual Arc at `crates/rdocx-oxml/src/document.rs:13990`, `:14075`.

The proposed needed-owner policy follows those actual boundaries. Control None discards only that control's tentative birth rows and local observation Pending. Successful controls without an eligible paragraph likewise have no paragraph-birth consumer. An allocation-free scalar must retain whether a required consumer was reached after row growth stopped. Pending from an earlier sibling/root is not cleared. Source: `.claude/plans/F-X355-design.md:667`. This is an explicit proposed policy change for the local observation channel, not an assertion that existing error handling already implements it.

An eligible successful control transfers its needed birth Pending to the root. Q430/Q436 then retain it through complete old lower and Native success, with reached old errors first. Outer F353 producer failure remains a separate public-root channel, not locally discarded observation Pending. Sources: `.claude/plans/F-X355-design.md:394`, `:503` and `:669`. The proposal does not discard failure for an actually required positive or expose successful unbound rows.

## F353 reconciliation and remaining gates

F353 already selects generic plain capture over its real slice and chunk BufRead inputs, while mapped proof remains slice-specific. Its common-loop contract retains original record/error/Writer ordering and actual borrowed-remaining checks. Sources: `.claude/plans/F-X353-design.md:860`, `:867`, `:869` and `:972`.

The final F355 reconciliation at `.claude/plans/F-X353-design.md:1103` and the proposal at `.claude/plans/F-X355-design.md:673` preserve that selected generic plain work, the same event/emission core and slice-only birth/mapped proof. F355's statement preserving existing plain contracts is read with that explicit selected F353 signature change, not as rescinding it. No mapped generic expansion, new public callback/trait, duplicate loop or extra F353 operation method is selected.

Actual common factoring, borrow/type feasibility, current COW/emission handback, local/root Pending wiring and copy/peak funding remain implementation gates. The proposal counts its core function, eight lower methods and three lower types in HLD03/04/10/14 and SemVer/F321 without claiming API availability. Source: `.claude/plans/F-X355-design.md:675`.

No new defect, smell or nitpick is established in this bounded proposal. It does not close all A5/A6/B1/B2 domains or provider/formal/final acceptance.

Read ordinary source. No source or shared record was changed. Only this report was written after confirming its path absent and untracked. No runtime/test execution, Cargo, target, script, controller, process record, probe, held tree or stopped alias task was accessed. End review without remediation.
