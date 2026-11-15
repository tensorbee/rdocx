# F-X368, affected contract review, pass 1

Reviewer: Codex /root/contract_334, independent of Root's F368 draft/F344 revision3 and the fresh agent's priority recommendation. Audit only. This is documentation contract review, not an implementation microscope or full F344 design approval.

Verdict: 0 defects, 0 smells, 1 nitpick. Original F344 S1 is closed at the documented mechanism level. Its runtime qualification remains pending. The new F368 draft needs N1 before a zero-finding contract verdict.

## Defects

0 defects established by this affected contract audit. No product was compiled or executed.

## Smells

0 smells. The original ambiguity in delayed diagnostic priority is resolved by the revised rule, with the necessary compatibility exception explicit.

## Nitpicks

### N1, pin the spec references to identifiable existing sections

.claude/plans/F-X368-design.md:20 and .claude/plans/F-X368-design.md:22 name broad resource/atomicity and semantic-test subject areas without an existing section title, anchor or line range. The HTML/Markdown entry at .claude/plans/F-X368-design.md:21 also supplies no precise location. The design template explicitly requires specific sections rather than whole documents at .claude/commands/design.md:202. These references do not let a reviewer locate the actual applicable clauses without another document-wide search.

Replace those entries with exact existing headings/anchors or bounded clause ranges. The sole F344 draft already pins the actual HLD10 import clauses at2183-2203. HLD12 has existing Test taxonomy and The hash harness sections. For HLD04 identify the concrete applicable section or explain its non-applicability to this documentation-only change. Preserve the already precise WORKFLOW and sole F344 priority-section references. This is a citation correction, not a request for another algorithm, API, test or story.

## Original order and S1 closure

Current html.rs:577 checks complete input bytes before parser construction. Lines590-620 count original events, then check their own depth or retained text. Source-element bookkeeping at:624 precedes the immediate raw diagnostic cap at:636. Thus an earlier unsupported diagnostic can prevent a later event check, while a raw event's own retention failure wins over that event's diagnostic. The bounded HTML writer/UTF8 conversion follows successful original-event processing at:652-659. The revised F344 rule at .claude/plans/F-X344-design.md:41 preserves this ordering.

Revision3 at .claude/plans/F-X344-design.md:43-47 now defines the previously missing interaction: ordinary immediate diagnostics outside unresolved exact openings, online same-parent/top-stack pairing inside a bounded segment, retirement at a real admitted End, flush in original event order before requesting another event, and exclusion of the failing event/suffix at a hard cut. Parent openings can survive children, but actual container retirement prevents equal-depth sibling pairing. Mismatched closers do not pop another mark.

At a cut, completed pairs, definite drops and still-live unresolved openings have different dispositions. Only definite admitted drops arbitrate against the saved original scan error. Natural EOF retires remaining openers and retains the old final depth check. This does not pretend that an unobserved suffix proves an opener paired or unpaired. Completed-pair admission and unresolved-at-cut priority can intentionally expose a later failure, including for a full input that would leave an opener unmatched. That compatibility consequence is explicit at line47 and in F368:30. The old unsupported-only fast path remains immediate. No contradictory universal first-error guarantee remains in the affected rule.

The15-row matrix is static, with exact message/location and parser-premise validation explicitly due at F344:51. S1 documentary closure is not executable RED/GREEN. No parser membership, changed priority, new nesting refusal or wrong-priority mutant was executed in this audit.

## Consumer, resource and completion boundaries

The actual public path projects before HTML/template import, remaps original link/image ranges and checks combined diagnostics at html.rs:896-936. The local-image route projects before DOM/image discovery at:763 and delegates to the same public importer at:862. The ordinary file route checks read/UTF8 before from_markdown at:947-954. CLI reaches the local-image entrypoint at commands.rs:788, while Python document.rs:10587 delegates to the native options method. Revision3:53 and:70-74 correctly retain real public/shared combined-limit, source-range and atomic template controls rather than substituting a copied small-limit merge.

Current defaults are64MiB input/retained bytes,100000original events and256original parser depth, html.rs:152-155. Revision3:49 bounds added segment metadata/control flow by admitted events and explicitly discloses lookahead beyond an old diagnostic exit, ordinary allocation/panic consequences and pulldown internal preprocessing limits. It adds no Source/Field allowance, public API or recoverable allocator policy. No suffix event is requested after the first failed original check. Converted events do not erase original raw accounting. Full allocator/time equivalence is not promised.

F368:32 and:58-70 keep this story documentation-only with independent documentation review and affected metadata gates. No dependency-prefix exception, F344 implementation approval, product checklist closure or automatic dependency completion follows. HLD14 is its declared change list, and product HLD10 remains F344's work. Current14-space judging, nine mutants, exact code guards, public bindings/resources and all final union riders remain pending. Missing pending execution is not an invented finding.

## Identity and limits

Reviewed F368 draft SHA16b63b4823af5a79724ca34973776995a4b35ffae98d65344da9e03da73a1c65 and sole F344 revision3 SHA67d1dd1c0879a7ff86b643cb4aeef226b36a50bcc3a27d533892a2921930a955. Original independent report SHA8fb9df5d595ef5deb5e492167a1e474fe88872b99ccc8f3997436626f86a0c5c authenticated. Priority note SHAb5a40f1d81555be6d9787e6325a86487663e9c8e4e57390ba46c28c3e9d2b290 and manifest1de6c65894ebb3c7aba16de71ab1d9b1569c717ced473a3787dc04526d116808 authenticated. Current importer remains1239c9bd and writerb6398b97. Intake98a8b03f and current Q102/HLD368 inspected. Exact source/document hashes are sealed in the private review packet.

No Source, Cargo, executable replay, target, canonical plan/status, baseline or commit change occurred. Product26 and tests24 are untouched. All newly proposed cases are UNEXECUTED. This review does not approve all F344 or supply any implementation/product GREEN. The audit ends with this report and seal. All ownership returned to Root.
