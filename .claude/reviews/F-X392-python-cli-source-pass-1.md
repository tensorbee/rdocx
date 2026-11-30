# F-X392 Python and CLI candidate source pass 1

Defects: 2. Smells: 0. Nitpicks: 0.

## Scope and provenance

Independent candidate-only assessment. I authored neither afterimage. Authenticated handover6a091119, all21 payloads underf4b58a868cc5d1d0b3bc3f05da2e91d31890644b24cca4edbfcafa2e62d53251, Python afterimage8cc8a2bd232c6ca269e965b9cd327028bf4c863564650fab8190ac6a59949782 and CLI afterimage685ace086bb85a31d04b347607570f35ff88a30c9593c4fcbb0749b3d5cf18ba. All355 live source/30 configuration guards match, with Native7260a22f unchanged. Both old files are exact candidate prefixes. Candidate Python AST parses without import or execution.

Read the proposed tests/banks, actual public binding/CLI methods and pinned Native serialization contract. Static literal reconstruction independently proves all four Rust wire banks equal the Python banks and frozen SHA256 values. No source or helper import, pytest, Cargo, compiler, binding, CLI, Word, target or product execution occurred. Only this review is written.

## D1, CLI endpoint serialization requires a mutable document

`.claude/scratch/F-X392-python-cli-candidate1-20261130/integration.rs.after:11321`

`.claude/scratch/F-X392-python-cli-candidate1-20261130/integration.rs.after:11324`

The positive endpoint loop binds document immutably, then calls document.to_bytes. The actual pinned Native signature at `crates/rdocx/src/document.rs:33113` requires &mut self. The candidate therefore cannot compile as written, blocking the integration artifact before either CLI selector can execute. This is a source-confirmed borrowing defect, not an executed compiler failure or semantic RED.

Make this endpoint binding mutable. Retain both the file-byte graph assertion and the independent opened-document serialization graph assertion, including the zero-revision check. No production or oracle change is needed.

## D2, the new CLI attribute reader calls a deprecated locked API

`.claude/scratch/F-X392-python-cli-candidate1-20261130/integration.rs.after:11119`

`Cargo.lock:1454`, in the pinned F392 worker.

fx392_cli_word_attribute calls decode_and_unescape_value. The actual locked quick-xml0.41.0 declaration in `quick-xml-0.41.0/src/events/attributes.rs:341` explicitly marks that method deprecated and selects decoded_and_normalized_value as its replacement. This new warning fails the required strict warnings gate even after D1 is fixed. No lint run is claimed here.

Use the current decoded_and_normalized_value API with the existing reader decoder and explicit implicit XML1.0 version, as the repository's current attribute readers do. Preserve namespace-qualified attribute selection and the fixed semantic value. Do not suppress the warning or replace resolved attribute identity with spelling.

## Bounded API, input and oracle assessment

The Python options match the existing compare signature at `crates/rdocx-py/src/document.rs:15245`. Its Native error path returns before binding publication, while successful changed publication uses the existing conservative owner policy. The candidate tests use the actual RdocxError class/message, real retained paragraph/run operations, a factory-created note with existing public add_footnote/move_content methods, and an actual frozen Revision value from a prior successful comparison. The factory note is honestly separate from the exact imported fixed pairs. No public imported-note getter is invented.

The40 planned Python nodes comprise36 fixed shape/mode cases, the factory-note control, the earlier-success/timestamp control and two ignored-main cases. Successful additions reopen pending output and compare both All endpoints against independently frozen input graphs. Refusals preserve both operands and do not resolve a nonexistent pending result. No private package or source-only binding execution substitutes for installed evidence.

Both literal constructors retain the exact four controlled five-member wires and eight fixed roles. Python checks whole SHA, CRC/member inventory and graph before construction. Rust's readable literal banks are statically byte-identical, with written/readback equality and fixed graph assertions before CLI comparison. It accurately claims no runtime Rust digest. Endpoint graphs include physical reference identity, direct paragraph/scalar position, reference-only run status, signed normal definitions, marker membership, special shapes, footnotes relationship and zero revision/range residue. This bounded graph coverage does not waive the explicitly pending full old-domain riders.

The CLI matrix selects20 refusal cases, each with absent and nonempty preexisting outputs, plus16 successes with public list/accept/reject and both fixed endpoints. Failures require exact code1/message, empty successful JSON channel, unchanged inputs and no output creation/replacement. Two ignored-main cases are separate. Existing CLI comparison option and JSON fields match the inspected implementation. The proposed tests add no dependencies, file/module, external fixture, environment skip or collection waiver.

No additional concrete defect, smell or nitpick is established within this candidate scope. Normal correction and independent affected assessment are required before application/compilation. Actual installed/CLI catalogues and bodies, full lifetime/domain riders, seven mutants/restorations, HLD, LOCAL, microscope and final gates remain due. Defects: 2. Smells: 0. Nitpicks: 0. END.
