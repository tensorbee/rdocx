# F-X410 microscope working pass1

Reviewed: four actual working files,583 insertions and55 deletions, against Base/HEAD18f9f9494db40fed7f205d0b034c5a39239731a2 on work/f-x410-codex. Actual status contains only lower paragraph_properties.rs, Native integration_test.rs, Python test_core.py and HLD04. Independent review of the b2-authored implementation plus Root's later two-file formatting supplement. Only this review file was written.

Verdict: 0 defects, 0 smells, 0 nits.

## Contract, source and phase

Read implementation HANDOVER first, Root format supplement second, canonical microscope/design/risk guidance, complete approved18860-byte F410 plan SHA-256d766c444e5ba94828a129a848889597d512904e1d5ef616bef7c66343e19c984 and Q2402 existing-API contract assessment. CURRENT_SPRINT and BACKLOG both record F410 in-progress. No status or source changes were made in this pass.

F = .claude/scratch/F-X410-Root-format-phase2-20261204/FINAL. All four frozen images matched SOURCE4.json and actual held worker files: lower284452/a496483c, Native2448549/aff724f0, Python1494198/13b45b45 and HLD282911/20e3fbe4. Read the full Base-to-working diff and affected execution paths. The formatting supplement is a separate authenticated phase after the source author ended, not another semantic authoring claim. No helper or test was executed by this reviewer. Python AST parsing was static, without importing product code.

## Correctness and preservation

The new dedicated scalar writer at F/crates/rdocx-oxml/src/paragraph_properties.rs:3553 consumes the actual retained source header and namespace-qualified Word val. It does not send cnf_style through ST_OnOff. Same-value Some preserves the retained lexical source through the existing publication-declaration policy. Changed Some records only owned val-content spans and uses the existing escaped-attribute writer. The checked length calculation matches that escaping, bounds the final buffer and reserves existing emission work before the final merged allocation. Actual output still reaches PropertyReplayContext::write_raw, including its original/destination namespace/refusal and transport behavior. None has no generated cnfStyle event.

The cnf-only pre-event selection at lower3709 includes selected/earlier modeled carriers for a clear. The raw emission branch at3952 removes only their Word val, preserving nonowned attributes, spelling, declarations and opaque suffix. Earlier modeled duplicate values cannot revive on reopen. Named-only and expanded raw-only entries retain their actual nonprojecting domain through the ordinary raw branch. Selection still uses the original carrier/duplicate flags, while effective occurrence placement at4056 applies the existing boundary convention without promoting a synthetic Run or assigning source authority.

Bounds in the lexical scan follow the actually parsed header and checked reader offsets. Quote scanning must terminate, ranges are encountered in source order, and final slices remain within the consumed attribute header/raw owner. Checked length/overflow precedes final capacity. No new unchecked public index, panic assumption, namespace decoder family, retained field/type, trait, feature, module or API was introduced. The helper performs substantive scalar-span selection and actual replay rather than forwarding-only indirection.

The original cnfStyle reader domain is unchanged: Empty val-bearing source may model and retain an attribute carrier, while named-only and expanded raw-only source remain distinct. No new named-flag semantic decoder or precedence normalization is added. The genuine Boolean and justification paths remain inside the unchanged alternate branch at lower3807 onward. Some duplicate raw occurrences continue their ordinary replay when a current scalar is present. The clear branch is restricted to the cnf slot and its actually modeled ownership flags.

## Tests and compatibility challenged

Read actual preserved RED3 raw streams and END metadata. Lower four original bodies produced2PASS/2FAIL, with scalar and clear bodies failing. Native two bodies both failed after genuine dirty publication, at the missing twelve-bit scalar and erased opaque payload assertions. These are old-production semantic failures with actual bodies, not compile/setup errors or hypothetical RED. They supply no repaired GREEN credit.

The current four original lower bodies and two Native controls retain their deciding assertions, with later rustfmt-only presentation changes separately preserved. Some writer tests cover unchanged/changed multibit String values, real alias/local bindings, ordinary Source/Publication paths and retained escaped fields. None tests include two actual assigned occurrences and reparse the complete output. Expanded raw/comment/PI and named-only partners remain nonprojecting. Boolean-off and justification neighbors detect an unintended shared-toggle rewrite.

Two additive lower controls are source-backed and remain UNRUN. The quota/namespace body at lower4546 uses actual WordOperationWork::model_fields and FieldXmlEmission, not an empty disabled work object. It requests a genuinely amplified escaped value before final output, checks real refusal and empty sink, and pairs a destination shadow refusal with a successful local declaration. The observed control at lower4605 uses the existing public CT_Styles::full_publication_plan, rather than exposing its private observer constructor. It checks actual conservative XML and reopened Some/None without fabricating a modeled None event or a Source capability. Runtime source/observer/accounting qualification still must be inspected after actual execution.

Native public calls respect Q2402: the pre-edit getter belongs to immutable ParagraphRef, then a separate mutable setter borrow, fresh getter and reopened getter are used. No held Rust reference crosses the mutable document operation. The actual existing setter is a direct optional String assignment at crates/rdocx/src/paragraph.rs:2538, and getter decoding remains unchanged at3438. Dirty add_paragraph prevents unchanged main-part reuse from hiding scalar corruption. Synthetic source injection is local regression evidence, not Word-produced parity.

The Python control uses real existing Document.from_bytes/add_paragraph/save/reopen, actual held and fresh wrapper text/XML and exact saved attribute/scalar assertions. Its global io/re/zipfile imports and Paragraph.xml getter are present. No nonexistent Python conditional-formatting getter, new stub or public exposure is invented. The code is syntactically valid, but source inspection and AST parsing are not installed binding invocation evidence.

HLD04 at F/docs/hld/04-opc-and-packaging.md:1841 describes the implemented String/val-only replay, nonprojecting source and conservative cleared observation. No layout algorithm, unit/default, named-flag semantic, public signature or inherited style region policy changes. Current layout consumers continue reading the same cnf_style String. Their runtime/harness stability remains an actual gate, not an inference from this diff.

## Not found and remaining acceptance

Correctness, contract, panic/bounds, OOXML order/namespace/preservation, discriminating test design and structural aspects produced no concrete finding. None paths and source/current roles were traced through the actual positioned writer, raw helper, generic neighbor branch and public consumers. No code was fixed inside review.

All current repaired/additive lower6 and Native2 bodies remain UNRUN on this frozen source. This pass does not credit successful Source/Styles intervals, quota/error assertions, installed Python, layout/current publication, hash49, scoped/full verify or full A1-A7/C1-C5 acceptance. The existing49 baselines remain immutable. Root owns the next actual finite GREEN, artifact/source postauthentication and remaining story gates. Review pass ended.
