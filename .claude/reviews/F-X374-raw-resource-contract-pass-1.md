# F-X374 RAW resource contract pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

## Scope and provenance

Independent assessment of the Q1561/Q1562 material direction, not implementation. I authored neither this proposal nor the typed product. Read the handover, complete resource proposal, cached-caller inventory,20 focused groups, exclusion hunk and actual affected owner/reader/writer sources. Authenticated handover05c8f006, all19 payloads under17bbec313a6fa32c67b47387ff26df9eab488bbc358b12a618f87aa9acf1665c and current355 source,7333 tracked inputs,30 configuration and24 Native maps without mismatch. The worker remains compiler-fix2. No source/helper import, Cargo, compiler, product, target or runtime action occurred. Only this review is written.

Actual CHECK2 is typing evidence at its own epoch. No resource enforcement, MC correctness, public C3, installed parity or complete implementation result is inferred.

## D1, the proposed Q1562 exclusion uses a prefix test instead of exact record identity

`.claude/scratch/F-X374-Q1561-Q1562-resource-proposal1-20261130/Q1562-EXCLUSION.diff:12`

`crates/rdocx-oxml/src/text.rs:1399`, in the pinned F374 worker.

The proposed filter excludes a reserved-position member when is_root_attribute_record returns true. The actual existing function is only raw.starts_with(b"<rdocxRootAttributes"). It also returns true for a different tag such as rdocxRootAttributesOther. At the new reserved position, that unrelated member is therefore removed from the old raw_bytes allowance by this hunk.

This contradicts the selected direction's exact-vocabulary rule at `RESOURCE-PROPOSAL.md:96`, which explicitly says a same-position different tag is not a context record, and its exclude-only-the-actual-new-record rule at104. The hunk preserves ordinary-position and missing-position cases, but those do not cover this reserved-position lookalike. This is a concrete proposed accounting-classification defect, not an applied product failure or evidence of new Source credit.

Use exact reserved-record identity for this exclusion, preserving the owning metadata validation/error order and leaving the legacy broad root-record helper's other callers alone. Do not add another XML scan solely for allowance classification. Retain the selected version/status/roster validation at its actual owner. Add a fixed reserved-position different-tag partner alongside the already planned ordinary-position and missing-position controls, proving its old byte contribution remains. Preserve the single-hunk proposal and issue a separately sealed correction before adoption.

## Existing-owner handoff assessment

The main Q1561 direction distinguishes immutable RawMcInput facts from active work ownership and retains only facts in models. Its coupled operand carries actual bounded ownership through RAW-only readers independently of Field map/registry. The proposed standalone owner comes from the actual OriginalCaptureWork::admit at `document.rs:9387`, which currently discards its checked allowance after comparing needed. Scoped source routes use prepare_part's real cumulative capture/insertion counters and checks at9229 onward. The private cache discriminator and explicit constructors/owner pair avoid a fresh allowance on each cached read.

The four actual cached readers have mutable operation owners and already check source identity/map preparation before classification. The proposal preserves that ordering, restricts loans to concrete fields, debits all outcomes and forbids retaining an operation loan in model records. The document_block and placeholder constructors-only adapters are named substantive consumers, with the old tuple/map/error choices retained. All current cache producers, repeat/empty paths and real None admission routes require explicit migration. A missing bounded owner cannot silently select unbounded mode or infer ownership from equal bytes.

The selected unbounded Vec/model-view roles retain old policy, with nonzero measured work and checked capacity plans. Enabled output reservation and run source-growth owners remain separate from capture demand. Link/region geometry, Arc/receipt overhead and visits are measured without inventing an XML-byte quota, Field registry, Source range, reset or allowance. Policy-only delivery has actual inventory consumers and cannot replace a required retained C3 reader.

## Errors, plans and deciding controls

The sticky bounded-refusal state is distinct from unavailable proof. The actual outer Result boundary must settle old input/map/property/constructor/modified-save errors before a new pending RAW refusal, retain the receipt through nullable children and debit failed attempts. Public retained-model Option views keep their old shape without a fabricated hard owner. Output checks retain old local namespace/map/shadow/typed order and propagate a newly reached reservation failure without claiming later branches ran.

The local borrowed segment/header plan, real output/map reservation, appended Ignorable lexical spelling, saved current-input scope geometry, lazy no-RAW snapshots and model-clone observations are concrete completion requirements. They do not yet prove implementation capacity or lifetime correctness. The20 controls include bounded/unbounded/cache/RAW-only/Result discrimination, source-first errors, exact map demand, public C3 and installed same-input parity. R14 needs the D1 reserved-position tag partner. No additional defect, smell or nitpick is established in this material direction.

Root adoption and source changes remain pending correction and different affected assessment. All initializer/caller/Result migrations, meaningful omissions, actual work/capacity controls, lower/Native/Python qualification, F387 union, HLD, microscope and final riders remain due. Defects: 1. Smells: 0. Nitpicks: 0. END.
