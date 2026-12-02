# F358, Source6 affected implementation, pass6

**Reviewed**: Source5 to Source6, two existing lower files,832 added and85 removed lines. Independent reviewer differs from the Source19 author. Read HANDOVER first, the complete affected diff, actual consumers, eight additive tests and operative approved G1/G2 coordination and current-raw contracts.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Identity and scope

Authenticated all35 members under manifest2080ce18cd8b3b49dc22469a1bbec117109fa9b7169d02cbfb6ddc1ea58781ef. Current text2981429B SHAfd6f61a0a94db7c29e8f94aa3e8e58a7eacdd10cee5accb2b48edea04dfb45da and ruby93529B SHA5a6c452a3ce764296f71e68350f158ef913dd57493545ec21280411311923d3c match the reviewed afterimages. Independently verified current7807/355 bytes, index and filesystem modes, config29, HLD5, branch work/f-x358-codex/Base11b52ba62cc2a321667e669f3afc8729e813ef3a, progress25499B454b1532 and canonical1545633B0d9. Reconstructed both complete beforeimages through bounded inverses. Other7805 tracked images and353 crate inputs remain unchanged.

This pass covers the five newly implemented lower APIs and their actual shared mechanisms. It does not treat acknowledged Native completion/carrier/lifecycle/REF, Layout/table/font, evaluator/SEQ, whole comparator or final provider work as implemented. Source6 is unformatted, uncompiled and unrun. The earlier Source5 CHECK0 has its own ended epoch.

## Defects

### D1, Q1968, checked property installation permits duplicate raw properties

`crates/rdocx-oxml/src/ruby.rs:649`, `crates/rdocx-oxml/src/ruby.rs:668`, `crates/rdocx-oxml/src/ruby.rs:671`, `crates/rdocx-oxml/src/text.rs:3087`.

The new preinstall checker reads only the first opening event of each current raw fragment, compares a copied list of five required names, and immediately breaks. It neither counts optional dirty roots nor completes the direct-root scan. A fresh supported paragraph Ruby can therefore receive otherwise complete properties with modeled dirty present and a raw `<w:dirty/>` child. The checker returns success. The paragraph-root setter replaces properties and commits at text.rs3092..3094 without a later property-cardinality check. The actual property writer emits modeled dirty at ruby.rs365 and then every raw fragment at ruby.rs379, producing two direct dirty children. Two raw dirty fragments are likewise accepted. This is a source-proved acceptance hole, not an executed counterexample.

The same early break also misses a required root following an allowed first root in one mutable fragment, for example `<w:producerOnly/><w:hps w:val="12"/>`. It does not consume a Started root's body or trailing content, so malformed remaining XML can escape this preinstall check. Do not infer that the added first-root hps test at text.rs72127 closes the complete current-raw contract.

The adopted contract at `.claude/plans/F-X358-design.md:2351`, :2353, :2368 and :2370 requires one summary across every current direct raw root, independent required-name occupancy, combined modeled/raw dirty maximum cardinality, actual local namespace shadowing, shared substantive recognition and preservation of real decode/root errors. A copied first-QName check does not implement that contract.

Repair the actual shared preinstall gate through the approved substantive recognizer/direct-root walk, preserving complete current raw bytes and qualified unchanged no-op handling. Require the old lock/readiness/error boundaries before affected-slot commit. Add actual checked-installer negatives for modeled-plus-raw dirty, two raw dirty roots, later required roots and malformed remaining content, with foreign names and opaque descendants as positive contrasts. Keep complete supported and genuinely qualified imported no-op positives. Do not defer this gate to an unrelated later writer or add a second numeric/toggle grammar.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Other aspects examined

The inventory at text.rs2828 preserves occurrence-based Field rows, zero-Ruby rows and shared addresses with separate actual outer contexts. Run tasks retain rt-before-base order and Finish tasks place work targets after children. Current normalization readiness is tested before exposing borrowed ready rows. The four paragraph APIs at text.rs3045..3095 share that inventory, and the standalone Field setter at text.rs3101 stages the actual Field before committing once. Lock and ready selection happen before the property replacement. Known-target rows retain the lexical candidate distinction without claiming Source authority.

Traced instruction ordering through ruby_instruction_positions and the old nested_fields_in_source_order, current display choices through the shared cached_display_choice, actual cache promotion, ordered mapped writer/parse/identity rebuilding and structural accepted-path replay. The two old materializer/bounded consumers explicitly pass false to the new private operand. Reversing that operand and its new true branch restores their old source exactly. The source_runs traversal keeps its physical run collection and ordering while checked selected metadata retains structural occurrences, including deleted reservations. No additional finding is recorded in these paths.

Inspected each of the eight new test bodies rather than accepting coverage counts. They assert shared addresses and separate contexts/routes, ready lookup sharing, postorder versus Ruby preorder, lock atomicity, pending true/None, scalar cache suppression, Simple/Complex held baselines, ordered marker/currentness preservation, deleted physical positions, missing versus imported eligibility and actual noncontiguous ordered ownership. Their outcomes are unrun hypotheses. The existing raw collision test covers one first required root and leaves D1 unchallenged. Runtime, public clients, HLD/API migration, real allocation peaks, Native first publishers, full microscope and LOCAL/final acceptance remain pending, without additional defect claims merely for those acknowledged future phases.

No source, progress, formatting, compiler, runtime, target, process or shared-state mutation occurred. Review END.
