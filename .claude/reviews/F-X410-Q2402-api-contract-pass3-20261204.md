# F-X410 Q2402 existing API contract pass3

Defects: 0. Smells: 0. Nitpicks: 0.

Independent narrow affected REVIEW TASK of the Root-authored canonical API correction. The sole plan is18860 bytes, SHA256 `d766c444e5ba94828a129a848889597d512904e1d5ef616bef7c66343e19c984`. Read the complete current plan, actual Native setter/getter and document paragraph accessors, and the previous clean independent contract pass2. No implementation or test outcome is inferred from this assessment.

## Existing callable and borrow domains

The corrected plan explicitly requires pre-edit immutable observation, then the mutable setter borrow, then fresh and reopened getters at `.claude/plans/F-X410-design.md:34`. Its consumer map now names the distinct actual signatures at line43, and A5 uses the same sequential observation law at line63. Q2402 at line138 expressly prohibits an invented mutable getter or a new API while retaining callable Python held-object coverage as due.

These are the existing source interfaces. `Paragraph::set_conditional_formatting(&mut self, Option<TableConditionalFormatting>)` at `crates/rdocx/src/paragraph.rs:2538` returns unit, leaves an absent properties owner alone for None, and otherwise assigns the current cnf_style from the optional owned selector value. The getter belongs to `ParagraphRef`, whose implementation starts at `paragraph.rs:2775`. Its `conditional_formatting(&self) -> Option<TableConditionalFormatting>` at line3438 reads the optional current String and maps it through the existing from_value decoder. No corresponding mutable Paragraph getter is selected by the correction.

`Document::paragraph(&self, index)` returns `Option<ParagraphRef<'_>>` at `crates/rdocx/src/document.rs:43758`. `paragraph_mut(&mut self, index)` returns `Option<Paragraph<'_>>` at line45206 and invalidates layout before obtaining the same paragraph-ordinal domain. A real supported Native sequence can retain the owned result of the immutable getter, end that immutable borrow, acquire the mutable paragraph and call the setter, end the mutable borrow, then obtain a fresh immutable getter and subsequently a reopened getter. It cannot continue using the borrowed pre-edit ParagraphRef across the mutable document operation. The revised plan now states that restriction rather than asking a regression test to violate it.

The correction does not replace document paragraph ordinals with direct body indices, change setter validation/None behavior, add a handle API, or claim that source-level API availability is a semantic runtime result. Existing Python held wrappers remain a separate callable binding obligation at plan line138. Their lifetime is not derived from the Rust borrow restriction or waived by sequential Rust coverage.

## Preserved scalar and None obligations

The previous independent `.claude/reviews/F-X410-contract-pass-2.md` remains the unaffected contract basis for scalar identity, actual None/no-generated-event replay, earlier assigned duplicates, nonprojecting raw partners and genuine Source/Styles geometry. This narrow correction does not supply a new independent implementation verdict on those branches.

Those commitments remain explicit in the current canonical plan: val-only source ownership and complete opaque payload at `.claude/plans/F-X410-design.md:28`, cnfStyle-only pre-event None classification and removal of all formerly modeled owned val attributes at line30, and real retained output intervals without fabricated modeled None observations at line32. The public None plus dirty append discriminator at line34 is preserved, including no stale revival, no opaque loss and genuine Boolean neighbors. Same-value/changed Some, current/reopen optionality, raw namespace checks, source/resource/error prefixes and the existing paragraph_properties-only production footprint remain selected. No new Source allowance or shared Boolean policy is introduced by the API correction.

No concrete affected defect, smell or nit was found. Q2402's existing-API contract correction is suitable for the next separately authorized remediation step. Actual compilation, source-origin scalar semantic RED, independently reviewed repair, complete A1 toA7/C1 toC5, installed Python qualification, applicable layout/HLD and unchanged49 baseline gates remain due. The cited old compile failure establishes an API misuse, not the deciding semantic RED or a successful repaired run.

Only this review file was written. No source, plan, scratch, worker or shared-state changes, helper import/execution, compiler/Cargo, tool/ENV/target/binary/runtime, process or network action occurred. Review ENDED. This report grants no source or execution authority.
