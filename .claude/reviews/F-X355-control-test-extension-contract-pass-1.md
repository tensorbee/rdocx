# F355 Q576 control-test extension contract review, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Reviewed only Root's focused Q576 preservation exception and its ordinary static source basis. I authored the earlier lower read-root prototype, including the original fifth subset-exclusion fixture. I did not author the new body-control proposal, its source work or Root's Q576 exception. This pass assesses that different correction, not independent recertification of my original fixture or its runtime. Read ordinary source and current plan/progress. No source or shared record was changed. No Cargo, target, runtime, helpers, controllers, scripts, process inspection, held trees or stopped path were accessed.

## Assessment

The original fifth test combines two different domains in one unchanged XML input: a self-closing table cell, whose paragraph is synthesized by its constructor, and a real top-level control containing an actual empty paragraph element. It compares ordinary/observed models, then requires every row to be absent. See `.claude/scratch/F-X355-read-root-feasibility-20261122/lint-source/document.fixed.rs:15349` through `:15361`. That is a valid historical first-slice exclusion, but its blanket assertion cannot remain mandatory when the selected extension requires producer-born body-control rows. Q576 identifies this precise contract conflict at `.claude/plans/F-X355-design.md:973`.

The static positive is grounded in the old control producer. The actual optional raw constructor invokes its substantive parser and returns Some only after successful parsing, preserving its old Result-to-Option fallback. The content parser recognizes a Body-owned qualified empty paragraph and dispatches the real empty-paragraph constructor. That constructor pushes SdtContent::Paragraph. See `.claude/scratch/F-X355-read-root-feasibility-20261122/source/before/crates/rdocx-oxml/src/content_control.rs:2559`, `:2578`, `:3271`, `:3283` and `:3800`. The declared inherited Word binding in the unchanged fixture supplies the genuine qualified context. No broader semantic admission or assumed malformed-XML recovery is needed for this proposed case.

Conversely, the cell contains no physical paragraph element to capture. Its constructor-created paragraph is not a second eligible envelope. Requiring zero synthetic cell rows remains necessary and distinct from the one actual control row. The exception preserves that distinction rather than weakening it to an unqualified nonempty-vector check.

The stronger successor contract requires actual final typed control/paragraph ownership before row claims, followed by exactly one row, exact enclosing body slot and Weak, producer path, empty-paragraph input envelope and borrowed lookup. This is concrete enough for the unchanged fixture: the top-level table occupies slot0 and the enclosing control slot1, with its real paragraph in the control's first content slot. The row must identify that enclosing control, not the synthesized table-cell paragraph. See `.claude/plans/F-X355-design.md:977`.

Using the identical stronger successor test in diagnostic and fixed images preserves the discriminator. A diagnostic absence failure is meaningful only after actual typed ownership premises pass. The historical executed exclusion did not establish those previously unasserted ownership premises, and Q576 explicitly makes no retroactive claim. Source feasibility and exact namespace/capture geometry still require their actual proof.

The selected change is narrow: retain XML bytes, ordinary-model parity and unaffected assertions, replace only the obsolete blanket absence expectation, and optionally rename that test. Other four reader bodies and every original canonical assertion remain exact. Separate new direct/nested positives and a genuine None/raw fallback remain required. See `.claude/plans/F-X355-design.md:979`. This resolves the preservation conflict without adding a public callable, manufacturing rows, repinning expected output from runtime or waiving unsupported-domain obligations.

## Limits and disposition

No concrete defect, smell or nitpick in the focused exception. Actual source delta, diagnostic/fixed type and runtime outcomes, needed-failure behavior, broader domains, COW/Native association, funding and provider/formal gates remain unqualified by this assessment. No fixes performed.

Pass ended.
