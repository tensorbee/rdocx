# F353 Native error-schedule supporting contract review, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: coherent conditional route for preserving the old Native event-error schedule while sharing one semantic target selector and one final Field recipe. This does not establish source feasibility, adopt the extra API, authorize source work or close F353. I authored neither this packet nor its proposed mechanism. My prior supporting-contract reviews remain bounded assessments.

## Authentication

Read HANDOVER first, full CONTRACT, CALL-CENSUS.json and PINS, then the actual Native/lower and locked dependency source. The output was absent and Git-untracked. Manifest `cfe4bc6495b76691b5498d7c332ddda77d1fc0ed32b12bb73702b408a412c626` authenticates all four members. All 18 pinned inputs match actual hashes and lengths, including the sole plan/progress, four locked quick-xml files and preserved complete-image packet. Independently reproduced all eleven literal occurrence lists in CALL-CENSUS.json with exact line/text equality. These lists deliberately include definitions, helper-name substrings and tests, rather than claiming each occurrence is a production call.

Let P mean `.claude/scratch/F-X353-native-error-schedule-contract-20261121/CONTRACT.md`. NF/LT/LD retain its actual canonical source meanings.

## Selected-span counterpath

The proposed `/x` example supports the bounded static objection to broad span infallibility. quick-xml's actual attribute state machine finds a key until equals/whitespace and then reads its quoted value. Its start-tag emitter treats the final slash-greater-than as the Empty delimiter, and namespace collection selects namespace declarations rather than QName-validating every unknown key (`/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0/src/events/attributes.rs:1222`, `:1285`, `src/reader/state.rs:312`, `src/name.rs:708`).

Native's resolved getter can therefore skip the unknown unqualified key and reach Word instr, while its separate raw attribute_source_span stops immediately at slash. The source-not-found error is reached only after actual semantic remapping selected a changed Field instruction (`crates/rdocx/src/field.rs:15681`, `:16222`, `:16273`, `:16299`, `:16320`). Unconditional span validation would add a formerly unvisited failure, and dropping validation would lose the selected old failure. P:23 states that distinction accurately.

The source-identity check is not a strict XML QName validator (`crates/rdocx-oxml/src/document.rs:7628`). The cited admission/namespace frontiers do not establish the claimed universal exclusion of this permissive parser shape. P:27 correctly distinguishes this static path from an actually constructed Source or executed result. No malformed-input runtime pass, schema-validity claim or new refusal policy follows.

## One selector and exact old validation timing

The proposed public selector returns Option of a decoded-instruction byte range and owned decoded target, not physical XML geometry or provenance. Its contract requires one implementation and removal of Native's duplicate semantic selection, with equivalence checked against actual hardcoded policy tests (P:35 through P:46). Actual Native reference_instruction_target returns the same shape, and remap_reference_instruction selects map membership, rejects same-name mappings, then constructs a replacement without another returned Result (`crates/rdocx/src/field.rs:15605`, `:16299`). Thus the promoted selector can gate the old Simple span visit without constructing a second Native replacement recipe. That is conditional architecture, not proof that the lower lexer already matches every Native case.

The inventory retains its existing event walk and actual insertion positions for Simple/completed Complex names, preserving order relative to hyperlink anchors (`crates/rdocx/src/field.rs:15415`, `:15438`, P:50). Its Text decode occurs before append_complex_instruction_text checks the collecting frame, while CData decoding is inside that guard. Remap Text and CData decoding are both inside the collecting guard (`crates/rdocx/src/field.rs:15298`, `:15304`, `:15447`, `:15816`, `:15831`). P:54 and P:73 preserve this real distinction rather than forcing both through a reordered helper.

Identity processing remains before reference validation at each actual Start/Empty event. Existing reader/getter/span errors retain Native Error::Other and their existing payloads. The proposed reduced collecting-state stack still needs exact source reconciliation, as P:65 explicitly requires. Final logical/physical Field replacement belongs only to the shared lower recipe after old event success, with no fallback Native decoder or second replacement assembly (P:77).

Ordinary hyperlink anchors correctly remain separate: the first getter can return before later malformed attributes, the relationship-id qualification pass ignores its own attribute errors, and map presence selects an edit even for a same-name mapping. Simple Field edits instead require a changed semantic name (`crates/rdocx/src/field.rs:15657`, `:16213`, `:16299`, P:75). Retaining those old anchor edits alongside identity edits preserves their actual no-edit/control behavior rather than silently converting them into Field contribution atoms.

## New errors, real work and open boundaries

The later lower whole-input recipe may add errors and real scan/storage work. P:99 preserves the actual Error::Oxml conversion for those new lower errors, instead of disguising them as old Native errors (`crates/rdocx/src/error.rs:11`). It also retains the higher old-owner/pending rule: successful completion of body_identity_edits' event walk is not completion of its caller's later application, admission, copy or reader sequence. Staging those new failures remains an explicit source-assessment obligation.

All seven direct production body_identity_edits consumers are named, and actual reverse-splice, selected-note clipping and scoped checked composition are preserved (P:103). The existing Source no-edit return is real (`crates/rdocx/src/field.rs:15876`). P:79 requires exact edit-vector/no-op correspondence rather than output-byte equality alone. Call-census coverage is not promoted into executed caller certification.

P:107 discloses repeated calls to one selector, the added whole-XML recipe scan and later authority recomputation as real work. Removed Native remap replacement storage does not finance those automatically. API/HLD/SemVer/F333 adoption remains separate. The malformed/valid/map-dependent/error-order controls, selector equivalence and physical expected-byte tests at P:113 are future qualification, not passes.

Derived chunk parsing, exhaustive image/capacity proof, forwarding/binding, scalar locks and stable ownership, G3/G4 transaction/error feasibility, F362 budgets/provider and every LOCAL/scoped/HLD/microscope/full/final rider remain open at P:115. Their explicit absence is not a new finding in this supporting contract. No source modification or execution occurred in this pass.
