# F-X244, all aspects, pass 1

**Reviewed**: `work/f-x244-codex` working diff at Base `c9161db2d4bdcba3b02bdabd467c8a76775fa3b9`, 18 tracked files, 649 insertions and 61 deletions. Independently checked binary diff SHA-256 `be624905a93e4e894a007ea8f410659fd6b04c0401d7152ff35dca7054b5acba`.
**Verdict**: 2 defects, 0 smells, 0 nitpicks.

## Defects

### D1, incompatible signature markers in rendered note stories can be ignored

`crates/rdocx/src/document.rs:77805`, `crates/rdocx/src/document.rs:77896`, `crates/rdocx/src/document.rs:77909`, `crates/rdocx/src/document.rs:77932`, `crates/rdocx-layout/src/engine.rs:549`, `crates/rdocx-layout/src/engine.rs:715`, `crates/rdocx-layout/src/engine.rs:14472`, `.claude/plans/F-X244-design.md:20`

The source check inventories the main body and selected header and footer stories. The shared layout path also consumes normal note bodies and text boxes. It only projects controls in the supported form model. An incompatible kind that drops out of projection cannot reach the signature check on placed fields, so the renderer can silently accept a known reserved marker in a rendered note. Bind validation to the actual selected story and layout admission context. Preserve visibility and placement policy for omitted stories. Include both note streams and text boxes in the publisher analysis and retain a supported marker in the same context as a positive control. `crates/rdocx-layout/src/engine.rs:1070`, `crates/rdocx/src/document.rs:77808`.

Independently reproduced the issue with the fresh installed Python extension at SHA-256 `9edcde6243380b47d7c6c1f4151826c5f111a22a73a48fdc0c525853c275bccc`. In memory, create a public document with one referenced footnote, then append an empty inline control in that note by rewriting the ZIP member. `rdocx:signature:note-text` with `w:text` published a PDF containing both `/Sig` and `/AcroForm`. A matching `w:date` control refused and named `rdocx:signature:note-date`. The `w:picture` version returned 8425 PDF bytes with no AcroForm and no refusal. The approved contract requires refusal with the offending tag for the picture case. Python routes through the shared Native publisher. `crates/rdocx-py/src/document.rs:17892`.

### D2, disposable patch construction files remain in temporary storage

`/private/tmp/rdocx-fx244-apply-tests.py:1`, `/private/tmp/rdocx-fx244-source.py:1`, `/private/tmp/rdocx-fx244-native.rs:1`, `/private/tmp/rdocx-fx244-signature-name.rs:1`, `/private/tmp/rdocx-fx244-native-test.rs:1`, `/private/tmp/rdocx-fx244-cli-test.rs:1`, `/private/tmp/rdocx-fx244-python-test.py:1`

The frozen worker's product and tests carry these edits. The temporary patch fragments and application scripts remain beside the scoped logs. Remove the disposable construction files. The installed wheel and extension, input hash receipts and actual execution logs support active sprint evidence.

## Smells

None.

## Nitpicks

None.

## Evidence and pending checks

- A244-1 covers the recognized text marker, an exact case-mismatch control, authored and allocated name collisions, body and selected header rejection, an inline caret, the unsigned field dictionary, normal appearance and a real pages 2 and 3 refusal. I traced the original before/after bit from layout's source boundary through the same final paint walk that supplies the page index and rectangle. An anchor is carried separately from removable leaves. `crates/rdocx/tests/integration_test.rs:62150`, `crates/rdocx-layout/src/paginator.rs:7279`, `crates/rdocx-layout/src/block.rs:803`, `crates/rdocx-layout/src/engine.rs:2790`, `crates/rdocx/src/document.rs:77877`.
- A244-2 and A244-3 exercise the new Python keyword-only false defaults and ordinary off equality, both deterministic archival profiles, and caller font input. CLI calls the same Native route and keeps its ordinary branch, target validation and staged publication. The worker recorded bytes from the same authored caller-font carrier through both installed Python and CLI. The installed runtime observation and changed public stub are available. Whole installed typing and stub checks remain scheduled for the integrated union. `crates/rdocx-py/src/document.rs:17870`, `crates/rdocx-py/src/document.rs:17952`, `crates/rdocx-py/python/rdocx/_rdocx.pyi:1170`, `crates/rdocx-cli/src/commands.rs:707`, `crates/rdocx-cli/src/commands.rs:834`, `.claude/scratch/F-X244-progress.md:16`.
- A244-4 has recorded local control and split refusals, occupied-path and missing-font CLI checks, and rejection of Python None. The installed prior-package negative observes the absent keyword. It has no credit as current-source behavior. A244-5, final pypdf and veraPDF, native Acrobat Reader and Preview actions including the signing offer, deterministic hash and pixel, applicable WASM, packaging, full installed and workspace checks remain pending. The review's Python reproduction uses memory-only packages. No Cargo command or native viewer operation ran in this review. `crates/rdocx-cli/tests/integration.rs:11894`, `crates/rdocx-py/tests/test_core.py:28891`, `.claude/plans/F-X244-design.md:47`, `.claude/plans/F-X244-design.md:64`.

## Not found

No additional panic, ordinary-route, XML serialization, naming or structural findings. The reviewed diff leaves the ordinary layout paint and existing PDF diagnostics entry points intact.
