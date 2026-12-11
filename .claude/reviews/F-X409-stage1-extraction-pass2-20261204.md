# F-X409 stage1 extraction pass2

Independent source assessment of a different author. Defects: 0. Smells: 0. Nitpicks: 0.

Read the initial stage1 HANDOVER and Root pass1 first, then the sealed stage2 Q2416 HANDOVER, whole affected sources/diffs, helper pair and all five additive whole controls. All50 stage1 and38 stage2 manifest members and stage2 input pins match. No source or runtime was changed by this review.

P = .claude/scratch/F-X409-extraction-baseline-tests-stage2-Q2416-20261204/FINAL.

The actual paragraph_properties.rs is279808 bytes, SHA-256 e391dadf7fde216f54e84ea9026705cf7ca7e6710ebccf4b9ec68790a238f7b5. properties.rs is84040 bytes, SHA-256 62cf187cdad55d299c55d9237e93c22cea7aa03688c85e8f652d537e07662031. The governing source is the stage2 SOURCE7 snapshot, not moving worker files.

## Q2416 closed

The same three comment lines now sit immediately above the actual shared helper at P/crates/rdocx-oxml/src/properties.rs:1154. They no longer describe the broader write_ppr_with_positioned_raw at P/crates/rdocx-oxml/src/paragraph_properties.rs:3551. This is exactly the comment-only difference from stage1 in those two files. No other byte changes in them, and the other five complete source7 images remain stage1-exact.

## Exact behavior-neutral extraction

The moved helper differs from the original only by pub(crate) visibility. The complete original body is byte exact. The PPr import at P/crates/rdocx-oxml/src/paragraph_properties.rs:15 resolves the same concrete helper, and all five existing production/private-test call expressions remain exact. The preexisting Reader/Writer/XmlVersion, Result and property namespace/attribute helpers resolve to the same existing providers. No owner argument, missing-val insertion, table occurrence policy, validation, namespace, escaping, reservation, work or error-order change is introduced in this stage.

The isolated extraction commit scope is only properties.rs and paragraph_properties.rs. The separate table/layout baseline additions must remain outside that move commit. No commit is made or authorized by this report itself.

## Five genuine existing-API baseline bodies

The four lower bodies at P/crates/rdocx-oxml/src/table.rs:5186, :5211, :5236 and :5262 use the existing table parser/writer, current public property structs and existing cnf_style field. They assert exact lexical row payload, changed Some/lower clear, a preserved cloned value and Boolean neighbor, Cell Empty/Start children/comment/PI, final assigning None and duplicate order, valid caller-built usize::MAX DATA and malformed/wrong-name/foreign/trailing refusal. No future helper, observer, binding method or Source authority is fabricated to make the tests callable.

The layout body at P/crates/rdocx-layout/src/engine.rs:18961 uses existing CT_Tbl/CT_Row and table_key_retained_bytes. Its expected delta is independently calculated from actual tuple capacity and payload capacity, with both genuinely spare. It does not call the production cost helper as its own oracle or raise a cache budget.

Independently removing the four lower and one layout additive blocks restores every original byte of both host files. Table reader/writer production at :2308/:2475/:3108/:3201 and engine row_properties_bytes at :8703 remain unchanged. Native integration, Python tests and HLD04 are also unchanged. Thus the current extraction does not hide the later preservation or accounting behavior behind a move.

All five bodies are uncompiled and unrun. Static callability and substantive assertions do not establish actual semantic RED, GREEN or branch coverage. Early baseline failures may leave later cases/assertions unvisited. Actual compiler/setup admission and finite whole-body feedback remain Root responsibilities.

Only this review file was written. Review ended with0 defects,0 smells and0 nitpicks. The separate F409 behavior, A1-A9, Source/Styles/namespace/work, public dirty append, installed/full-input, cache thresholds, HLD04, unchanged49 and final gates remain pending.
