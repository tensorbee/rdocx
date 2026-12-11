# F-X384 exact-definition formatter source review pass 1

Verdict: 0 defects, 0 smells and 0 nitpicks. The proposed exact-definition formatter harness and finite compile/run protocol are acceptable at source level. Compilation and all39 output frames remain UNEXECUTED.

## State and independence

Reviewed packet: `/private/tmp/s961-f384-debug-formatter-proposal1`. HANDOVER SHA-256: `958861c7c12e53ee991555cc8e68c1ee83b6e5a71cada4c4a965ca8766fb92e6`. MANIFEST SHA-256: `85af5a190dc3a4b7b8399209920e66a9b0145ac91f57885e8df74a932a55de99`. All8 payloads and33396 bytes matched declared hashes, sizes, full modes and mtimes, exact membership and regular single-link file requirements.

This reviewer earlier supplied read-only extraction-feasibility advice. Root authored the actual new harness, protocol and metadata. This is independent assessment of those artifacts, not independent review of this reviewer's own earlier advice. The actual Source5 assessment retains its original inherited-author limitations. No candidate, AST, compiler, Rust parser, function, helper or OS/process operation ran in this review.

## Exact type and harness

The first125 bytes of formatter.rs are the exact unchanged declaration and derive at canonical `crates/rdocx/src/comparison.rs:647` through line651. Extraction SHA-256 is `d5ba430e91a0aa63bf764248c55660630ecbd42a3ac52ad25c3142087a2318aa`. Original byte offset24817 and proposed Source5 offset25033 identify the same unique bytes. Whole original source SHA-256 is `23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3`. Whole proposed source SHA-256 is `eb509b84873d8be1ac896be7451665a81f673f049bdb6502437fa0d97ee53af0`. Actual source rows and extraction correspondence matched independently.

formatter.rs is exactly that declaration plus HARNESS-ONLY.rs.txt. Its whole SHA-256 is `308c2cde849bc6fa84772d95d15ceb52d39472cb8fdcbf4da500dcad09bee5bc`. The type has only two standard String fields and built-in derives. No manual Debug implementation, type-field reconstruction, quote algorithm, rdocx dependency or formatter mirror is introduced.

`formatter.rs:22` defines six finite input groups with0/1/1/2/2/1 items. At line38 the harness begins emitting literal field bytes and actual derived item Debug. Its vector and Ok-vector calls at lines42-44 use standard Debug. Three common frames per group plus three per item yield39 frames by inspection. The Result error type is unused(), which supplies no actual rdocx Error formatting evidence.

The emitter at `formatter.rs:10` bounds each value to16384 bytes, uses checked aggregate arithmetic and caps total encoded output at1MiB. Tab/length/lowercase-hex framing carries the actual emitted UTF8 bytes without guessed Python Debug expectations. Fixed IDs and fields contain no tabs or newlines. Argument refusal and final stdout flush retain actual IO failure behavior. Rust syntax and trait/type compatibility were assessed by inspection only. They have not been compiled.

## Toolchain and protocol

All65 declared compiler, host-library and target-sysroot regular rows, totaling362787265 bytes, matched actual streaming hashes, sizes, full modes and mtimes. The documentary symlink roster is empty. This authenticates current declared inputs, not loaded system-library images or an exhaustive SDK/linker dependency attestation.

BUILD-PROTOCOL.json fixes the actual rustc, sysroot, aarch64 target, edition, explicit flags and warnings policy. Its clean environment and new owned runtime/tmp/output paths avoid workspace Cargo and shared Target use. Source and tool rows must be rechecked before both compile and run. Compilation requires its own new Root grant. A distinct execution grant follows only actual successful compilation and admission of the new exact executable hash. The source proposal itself authorizes neither phase.

Expected IDs, item counts and39 frames remain requirements. Actual output needs full framing, decoded lengths, IDs/counts and raw-byte custody validation after a separate grant. Recorded external tool waits remain separate from unobserved compiler/helper/internal FD or OS PID/group scope. No invented process lease or complete-resource assertion follows from those waits.

## Limits and verification

A later genuine run can supply exact-definition/toolchain item, String, Vec and standard Ok Debug evidence for the finite inputs. It does not execute the type in the rdocx crate/module, public compare, actual captured diagnostics, Source5 projection closure, XML or48 characterization attempts. Surrogate Error type() cannot qualify actual Error Debug. Unsupported spelling must remain machine-unavailable in Source5 rather than guessed acceptance.

No product/provider/design approval, current RED, Native story acceptance, baseline change or main application authority follows. Separate Root admission, actual compile and run grants, terminal raw evidence and independent actual assessment remain mandatory.

Only file/hash/string checks and documentation prose verification ran. The exact report prose gate completed with0 violations. This review ends with the report.
