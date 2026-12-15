# F-X417, Reach 100 percent validator detection with zero valid-control false alarms across rdocx and rpptx

**Status**: completed
**Sprint**: S96.2
**Size**: M
**Depends on**: none

## Problem

Published `hadim/rdocx-skills/benchmark` validity results show `rdocx validate` at `87%` detection with `2/24` valid-control false alarms (and `11/11` `python-docx` control failures on undefined `CommentReference`), `rpptx validate` at `94%` detection, and `rpptx` text-frame authoring accepting XML 1.0 illegal control characters (`U+0001`) that `rdocx` already refuses. Closing the 4 missed `rdocx validate` rules, the 2 missed `rpptx validate` rules, the undefined-style false alarm and `rpptx` control-character refusal moves both validators to `100%` detection with `0` valid-control false alarms and `0` invalid files written.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, "Stored-package validation and damaged-input refusal".
- `docs/hld/06-presentationml-model.md`, "Presentation validation and authoring limits".
- `docs/hld/09-charts-spec.md`, "ChartML axis reference validation".
- `docs/hld/10-bindings-spec.md`, "Validation CLI and Python contracts".

## Approach

1. **`rdocx validate` missed rules (`crates/rdocx/src/document.rs` / `crates/rdocx-oxml`)**:
   - Enforce `CT_ParaRPr` (`<w:pPr><w:rPr>`) child order so `<w:ins>` and `<w:del>` must precede formatting children (`<w:b/>`, `<w:i/>`, etc.), rejecting `<w:pPr><w:rPr><w:b/><w:del .../></w:rPr></w:pPr>`.
   - Enforce ECMA-376 `CT_Tc` requirement that every `<w:tc>` contains at least one block-level `<w:p>` child (`docx.schema_tc_no_p`).
   - Flag duplicate `<w:bookmarkStart w:id="..."/>` across a document as a validation error while keeping document open/render lenient on existing files (`docx.ref_dup_bookmark_id`).
   - Flag duplicate revision `w:id` values across `<w:ins>`, `<w:del>`, `<w:moveFrom>` and `<w:moveTo>` as a validation error (`docx.ref_dup_revision_id`).
2. **`rdocx validate` false-alarm removal (`crates/rdocx/src/document.rs`)**:
   - Downgrade undefined `w:pStyle` / `w:rStyle` / `w:tblStyle` references (such as `NoSuchStyle` or `python-docx`'s `CommentReference`) from validation `errors` to `warnings`, matching ECMA-376 section 17.7.4.9 and Word's fallback behavior. Keep existing callers that inspect warnings informed without failing `rdocx validate` exit code.
3. **`rpptx validate` missed rules (`crates/oxml-opc/src/relationship.rs`, `crates/rpptx/src/`)**:
   - Reject invalid OPC `Relationship/@TargetMode` values outside `"Internal"` and `"External"` (for example `TargetMode="Sideways"`) in package validation (`pptx.opc_bad_target_mode`).
   - Validate chart parts in `rpptx validate` so any `<c:axId>` on a plot group whose ID is not declared by an axis in `<c:plotArea>` fails validation (`pptx.ref_undeclared_axis`).
4. **`rpptx` prevention parity (`crates/rpptx/src/`, `crates/rpptx-py/src/`)**:
   - Refuse illegal XML 1.0 control characters (such as `U+0001` through `U+0008`, `U+000B`, `U+000C`, `U+000E` through `U+001F`) when authoring text frame / paragraph / run text in `rpptx` and `rpptx-py`, matching `rdocx`'s existing write-time refusal.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Word and PowerPoint validation rules | `Document::validate`, `rdocx validate`, `Presentation::validate`, `rpptx validate`, Python `validate()` | Single shared validator in `rdocx` and `rpptx` plus OPC `TargetMode` check in `oxml-opc` | CLI, native Rust and Python validation parity |
| `rpptx` text control-char refusal | `rpptx` text setters and `rpptx-py` `text_frame.text` / `run.text` | Shared `oxml-core` XML 1.0 character validator | Native and Python authoring before save |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `rdocx validate` | Rejects misordered `<w:pPr><w:rPr><w:b/><w:del/></w:rPr></w:pPr>`, empty `<w:tc>`, duplicate bookmark `w:id`, duplicate revision `w:id`. Warns (exit 0) on undefined `w:pStyle` / `w:rStyle` | `crates/rdocx/src/document.rs` | Focused unit/regression suite covering all 4 errors and 2 valid controls |
| `rpptx validate` | Rejects `TargetMode="Sideways"` and undeclared chart `<c:axId>` with non-zero exit | `crates/oxml-opc/src/relationship.rs`, `crates/rpptx/src/` | Focused integration tests in `crates/rpptx/tests/` |
| `rpptx` text writes | Rejects `U+0001` before mutating state | `crates/rpptx/src/`, `crates/rpptx-py/src/` | Native and Python refusal tests |

## Dependency readiness

- Independent of other S96.2 stories. No blocking dependencies.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | DOCX with `<w:pPr><w:rPr><w:b/><w:del w:id="1" w:author="A"/></w:rPr></w:pPr>` | `rdocx validate` reports schema-order error and exits non-zero | `rdocx`, `rdocx-cli`, `rdocx-py` | `fx417_word_validation_catches_all_four_missed_rules_and_warns_undefined_style` | Included in `/verify --full` |
| A2 | DOCX with `<w:tc><w:tcPr/></w:tc>` (no `<w:p>`), duplicate bookmark `w:id`, duplicate revision `w:id` | `rdocx validate` reports each as an error and exits non-zero while `Document::open` still reads duplicate bookmark files cleanly | `rdocx`, `rdocx-cli`, `rdocx-py` | Same regression suite | Included in `/verify --full` |
| A3 | Valid DOCX referencing undefined style `NoSuchStyle` or `CommentReference` | `rdocx validate` exits 0 and records an advisory warning (zero errors) | `rdocx`, `rdocx-cli`, `rdocx-py` | Same regression suite | Included in `/verify --full` |
| A4 | PPTX with `TargetMode="Sideways"` or chart `<c:axId val="99999"/>` without matching axis | `rpptx validate` reports error and exits non-zero | `oxml-opc`, `rpptx`, `rpptx-cli`, `rpptx-py` | `fx417_pptx_validation_catches_bad_target_mode_and_undeclared_axis` | Included in `/verify --full` |
| A5 | Authoring `"bad\x01text"` in `rpptx` text frame or run | Returns `Err` / raises exception without mutating presentation state | `rpptx`, `rpptx-py` | `fx417_pptx_authoring_refuses_xml10_control_characters` | Included in `/verify --full` |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Valid `<w:pPr><w:rPr><w:del .../><w:b/></w:rPr></w:pPr>` vs misordered `<w:b/><w:del .../>` | First passes, second fails `validate` | Rejecting valid paragraph-mark revisions |
| C2 | Valid `TargetMode="Internal"` / `"External"` / omitted vs `"Sideways"` | First three pass, fourth fails | Rejecting valid external links |
| C3 | Undefined style in DOCX valid control vs genuinely broken XML | Undefined style warns with exit 0, broken XML fails with exit 1 | Disabling validation checks globally |

## Rejected alternatives

- **Failing `Document::open` on duplicate bookmark `w:id`**: rejected because real GOV.UK Word files ship with duplicate bookmark IDs and must remain readable and renderable.

## Test plan

**Test gate**: `regression` (in existing `crates/rdocx/tests/regression_test.rs` and `crates/rpptx/tests/` entrypoints, no new `tests/` binaries).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | `fx417_*` in `rdocx`, `rpptx`, `oxml-opc` | All 6 new error rules, undefined-style warning, `rpptx` `U+0001` refusal |
| local scoped | gate | `hash_harness.py --check`, `clippy -D warnings`, `wasm32` | Zero baseline drift, zero warnings |

## HLD impact

- `docs/hld/04-opc-and-packaging.md` (strict `TargetMode` check, undefined-style warning policy, duplicate bookmark/revision and `<w:tc>` validation rules)
- `docs/hld/06-presentationml-model.md` (`rpptx` text control-character write refusal and chart axis validation)

## Risk routing

- **Validation policy change**: check existing unit tests in `crates/rdocx` that might assert undefined style causes an error and update them intentionally where they tested the old error policy.

## Hash harness

Expected to be unchanged (`49/49` hashes identical).

## Implementation checklist

- [x] Add the 4 `rdocx validate` checks and downgrade undefined style IDs from error to warning.
- [x] Add OPC `TargetMode` validation and `rpptx` undeclared chart `c:axId` validation.
- [x] Refuse XML 1.0 illegal control characters in `rpptx` / `rpptx-py` text writes.
- [x] Add `fx417_*` tests in existing test entrypoints and update HLD04 and HLD06.
- [x] Run `/microscope F-X417 --working` (including `hygiene`) to `0/0/0` and `/verify --scoped F-X417`.

## Open questions

None.
