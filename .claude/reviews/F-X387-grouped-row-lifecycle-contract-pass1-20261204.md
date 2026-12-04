# F-X387 grouped row lifecycle contract pass1

Independent review of a different author's unapplied proposal. Defects: 1. Smells: 0. Nits: 0.

Read HANDOVER first, then the complete ALGORITHM, consumer census, input pins and relevant frozen original capture, grouping, materialization and decoder paths. All five proposal member pins and eight input pins match. Only this review file was written. No proposed helper, source or runtime was executed.

## Scope

P = .claude/scratch/F-X387-WIP15-grouped-parent-row-lifecycle-proposal2-20261204.

S = .claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2326-LOWER-A-IMPLEMENTATION1-20261204/CHECKPOINT-LOWER-A17-WIP15-Q2396-CAPTURE-INTERFACE-20261204/SOURCE/crates/rdocx-oxml/src.

P/ALGORITHM.md is 22714 bytes, SHA-256 3f70ab600934a24684b4f1f2dcc68a9613c8fc2cdb501811a37713525b3d0030. Frozen text is 3086260 bytes, SHA-256 1f7343f511076228794e3b664572011310a61b0ccc7c3fb998bfe0a12ba89fbd. These are proposed operations against WIP15, not an applied Rust increment or full-A qualification. Existing source-bound 23 PASS remains separate.

## D1, Q-S961-INT-2407: descriptor-local row translation lacks the actual reconstructed shell occurrence join

Citations: P/ALGORITHM.md:58, :62 and :64. Actual producer: S/text.rs:25420, :25426, :25617, :25622, :25625, :25631 and :25634. Actual consumer: S/text.rs:4094, :4101 and :4361. Existing supported shape: S/text.rs:54103, :54121 and :54144.

The proposed copy relations are pairs emitted once per selected source range by assemble_field_source. However, one actual Outside Run is assembled from several such ranges. source_ranges pushes the Run opening, optional rPr, selected child ranges and Run closing separately. It repeats those shells for distinct Field/Outside parts. The genuine shared_field_source_fragments_retain_actual_run_properties_and_coverage fixture already exercises two Fields with before, middle and after Outside fragments and retained properties.

ALGORITHM:62 specifies projecting rows for each actual output copy and keeping a separate row-index translation per repeated copy. It requires each Close.opening and Raw.parent to resolve within that occurrence and refuses missing ancestors. It does not define how the several descriptors belonging to one reconstructed Run join into a single shell occurrence. A selected child or closing descriptor contains no copy of its original Run opening. Descriptor-local translation therefore cannot satisfy that requirement for the supported reconstructed Outside shell. Conversely, a single map keyed only by original row index would conflate repeated shells, which the proposal correctly prohibits.

This is a missing executable composition rule in the claimed complete algorithm. It is not a Rust compiler finding, an observed runtime failure, or a demand for completed implementation during planning. The ordered parent's mapping and retained original row payload supply necessary operands, but do not establish this cross-descriptor destination occurrence identity by themselves. Refusing the view does not close the selected healthy shared-shell route.

Recommendation: define the occurrence grouping at the existing source_ranges/materializer operation that actually selects each output Run shell. Join its opening, property, selected-child and closing descriptors into that occurrence, then translate row references across those descriptors. Keep distinct translations for each genuinely repeated shell and preserve output order, original holder identity and checked coverage. No new parser, byte/name search, guessed parent, model-derived tape or Source permission is needed. Include a decisive shared-shell Outside control with properties and repeated shells, alongside missing/crossed occurrence negatives and actual reached staging costs. Root must adopt the concrete correction before normal implementation.

## Remaining contract assessment

The lifetime premise is source-backed. The ordered parent starts without capture rows, while actual per-Run capture precedes decode and Arc retention. Old close, text and subtree consumers destructively remove rows. Retaining original payload in the same row vector with an explicit consumed bit addresses that loss without pretending the semantic append imports lexical capture. The proposal explicitly updates active filtering in captured_opening, context_close, context_text, captured_subtree and captured_span, preserves reset boundaries and reserves consumed-history reads for the selected destination-copy constructor. See P/ALGORITHM.md:9-34 and S/text.rs:4099, :4150, :4170, :4197, :4357 and :4450.

The selected holder census distinguishes actual retained Run Arcs, operation-local wrapper contexts and a validated borrowed enclosing capture. It does not infer a holder from matching bytes or elevate the virtual ResultRoot into a physical row. Destination input_openings starts empty and is filled by the existing decoder. Parent semantic indices and original capture-row indices are kept distinct during commit. These are substantive obligations, not a claim that the absent implementation already meets them. See P/ALGORITHM.md:38-64 and :70-78.

The algorithm preserves the old Outside decode/fold and actual summary, COW, publication, registry and enrollment Results before final paired model/tape commit. It calls out member crossings, original suffix relocation and refusal of partial or missing proof. Existing Begin/count guards remain unchanged until that complete commit is implemented. No additional concrete defect was found in those selected laws. Actual implementation must still demonstrate their caller and unwind closure.

Q2405 is separately addressed at P/ALGORITHM.md:80-91 by an explicit temporary tuple-span adapter while retaining the old public content_spans vector and unavailable context. Its None-path N entries, Range copies and real capacity cost are disclosed. The sketch does not count as compiled code or paid resource work. The selected checked staging and old-Result rules still govern its actual implementation.

Retention, semantic event copying, Arc creation/sharing, real capacity, repeated occurrences, ordinary None layout and failed-prefix work are explicitly charged obligations at P/ALGORITHM.md:93-102. No allowance increase, second row bank, XML bank, capture activation or Source promotion is granted. Actual allocation/layout/resource qualification and genuine grouped controls remain due.

Review ended with 1 defect, 0 smells and 0 nits. No source permission, adoption, compiler result, Native B, client, HLD, provider or full-A acceptance is supplied.
