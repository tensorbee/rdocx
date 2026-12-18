# F-X244, Signature field, bindings and CLI option

**Status**: completed
**Sprint**: S97
**Size**: M
**Depends on**: F-X243

## Problem

`Document::to_pdf_with_options` currently accepts general `RenderOptions` and writes the checked standard PDF. Python `to_pdf` and `commands::convert` each have caller-font branches that call the backend directly. One-bypass fixes would omit fillable widgets for existing font routes.

## Spec reference

HLD08, The PDF backend. HLD10, Rust and Python document APIs. HLD12, PDF qualification. HLD14, F-X244. Issue #381 pin in F-X242. ISO 32000-1:2008 §§12.7.2 and 12.7.4.5.

## Approach

Add Native `Document::to_fillable_pdf(&self, options: RenderOptions) -> Result<Vec<u8>>` and `Document::to_fillable_pdf_with_fonts(&self, fonts: &[(&str, &[u8])], options: RenderOptions, profile: Option<PdfConformance>) -> Result<Vec<u8>>`. An empty font slice uses the same bundled/system choice as the options-only method. `None` chooses ordinary PDF. The archival Python method uses the current deterministic font policy with a selected archival profile. Use one PDF route after existing font, view and profile selection. Add `fillable: bool = False` as the last keyword-only argument of `Document.to_pdf` and `Document.to_pdfa_deterministic(profile: Literal['pdfa-2b', 'pdfa-3b'] = 'pdfa-2b', *, fillable: bool = False) -> bytes`, with matching stubs. Existing Rust ordinary/archival signatures and Python diagnostics remain unchanged. CLI accepts `rdocx convert FILE --to pdf --fillable`, with refusal for other output and HTML/Markdown input before publication. A recognized signature marker yields one logical empty signature field using F-X243's writer and preflight. Use its nonblank suffix as the field name subject to the same deterministic collision rule. An ordinary tagged field with a case mismatch stays text. A reserved marker on a nonempty or incompatible control refuses with the offending tag. A signature marker must have exactly one placed widget to avoid multiple signing targets.

Carry `FormWidget::reading_order_anchor: Option<(usize, bool)>` from the existing Word caret metadata through the F-X243 descriptor. Record the exact associated leaf and logical before/after side during the same final page walk that records widget geometry. Preserve the source-derived caret side independently of display direction and transformed coordinates. An existing zero-advance owner leaf may supply the position without becoming removable paint. Publish the mapping only for a widget with no value leaves. Preserve the ordinary layout paint and existing form ownership behavior.

## Consumer map

| Rule | Entry points and outputs | Shared policy | Lifecycle |
|---|---|---|---|
| Opt-in | Native PDF/archival methods, Python public export and stub, CLI Convert dispatch | Share one layout-to-PDF selection after existing font policies and render-view parsing | Default, true, false, bundled, caller and system fonts |
| Signature | Marked control → physical geometry → `/FT /Sig` field/widget → Acrobat Reader | Empty field has no populated `/V`, and `/AP` still exists | Export, Reader signing offer, Preview fill/save and reopened signature state |

## Behavior contracts and evidence

| Surface | Expected behavior | Reference | Evidence |
|---|---|---|---|
| Omission and errors | Default and explicit false use existing byte path. Python `None` refuses as a boolean parameter. Preserve current typed font/view arguments and errors. Native returns `rdocx::Error` for lower PDF preflight failure. CLI validates applicability before replacing any destination. | Current Native, Python and CLI producers above | A244-2 to A244-4 |
| Signing | Recognize the case-sensitive `rdocx:signature:<name>` tag on a supported empty text control with a nonblank name. Require an empty signature field and Reader offer. Retain independently named other fields and apply the approved split-control refusal. No new signing callable. | ISO 32000-1 §§12.7.2, 12.7.4.5 | A244-1 and A244-5 |

## Dependency readiness

F-X243 completed the Q-S97-06 local dependency checkpoint at `6ae5e216c`. Its integrated source `2f1322a5b` is an ancestor of the F-X244 claim. The approved provider cases passed on the integrated source, and independent microscope pass 5 cleared the worker diff. External form, conformance and viewer gates remain final.

## Acceptance criteria

| ID | Input | Expected | Consumers | Local evidence | Final evidence |
|---|---|---|---|---|---|
| A244-1 | Marked control beside same-looking unmarked text control, including an empty inline position between marked words | One empty `/Sig` at marker rect, remaining `/Tx` intact, stable field names and before/Form/after order | Native, writer, Python and CLI | `fillable_pdf_signature_marker_is_exact` in existing Native integration entrypoint | pypdf and Reader signing offer |
| A244-2 | Same DOCX through Rust, installed Python and CLI with true using bundled/caller font branches | Same field graph and positions and correct typed default | All three | `test_fillable_pdf_public_options` in existing Python suite and `convert_fillable_pdf_validates_output_format` in CLI integration | Installed Python strict typing and native matrix |
| A244-3 | Omitted option and explicit false across applicable routes | Byte equality on identical input and font/view policy, with no form dictionaries | All three | Existing hash route and A244-2 cases | Full deterministic hash |
| A244-4 | Non-PDF output, unreadable required font, invalid Python `None`, or one control spanning pages 2 and 3 | Actual public refusal, prior file untouched and no partial output. A split-control error identifies the field and pages 2 and 3. Ordinary PDF still exports. | CLI, Native and Python | A244-2 cases | Installed and full suites |
| A244-5 | Same qualifying form in Reader and Preview, with empty signature slot and static prose next to an existing field value | Fill or clear the existing value, save, reopen and inspect the visible and persisted result. The old value does not reappear, static prose remains visible, and Reader offers the signature slot. | Native viewers | A244-1 structural case and F-X243 A243-2 | Record viewer SKU/build, input/output hashes, actual action steps and observations |

## Test matrix

| Case | Modes | Expected | Discriminates against |
|---|---|---|---|
| C1 | True/false/omitted through default and caller-font paths | Widgets only when requested, identical ordinary artifact | One producer branch bypasses opt-in |
| C2 | Exact marker, near match and other field with duplicate stem | Signature only for approved marker and no name collision | Interprets arbitrary tags as signatures |
| C3 | User enters text outside the page subset and reopens both viewer saves | Field contents and target widget still render | Appearance-only initial success |

## Rejected alternatives

Adding a required field to `rdocx::RenderOptions` breaks external struct literals. Reusing a template text value as a signature would expose a populated or incorrectly typed field.

## Test plan

| Timing | Category | Test | Assertions |
|---|---|---|---|
| Scoped | regression | `cargo test -p rdocx --test integration_test -- fillable_pdf_signature_marker_is_exact --exact`, existing CLI integration binary A244-2 and installed `test_core.py -k fillable_pdf_public_options` | Actual paths and off equality |
| Final | differential | A243 structural/conformance union plus A244-5 | Preview 11.0 and Adobe Acrobat 26.003.22210 are installed. Verify actual Reader product mode and record build and app actions at execution. |

**Test gate**: regression.

## HLD impact

- `docs/hld/08-rendering-spec.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`

## Risk routing

Public API, PyO3, shared Native/CLI writer policy, external oracle and conformance. Run packaged installed Python methods/stubs/types, applicable WASM, deterministic hash and validated package dry runs. API addition is additive semver.

## Hash harness

Ordinary deterministic outputs are expected to stay byte-identical on this draft route. Any identified behavior repair requiring a baseline delta must be explicitly declared and reviewed before updating the baseline.

## Implementation checklist

- [x] Implement and check the approved Rust, Python and CLI signatures, both font policies, exact marker and caret projection, and the initial widget appearance in the focused Native, CLI, writer and installed Python regressions.
- [x] Run integrated artifact and viewer acceptance, including the signing offer in Acrobat Reader, editing and save/reopen in Reader and Preview, pypdf and veraPDF profiles 2b, 3b and ua1, deterministic hash and pixel, WASM, packaging and installed Python strict typing and stub verification.

The contract covers the named operations, imported states and public routes above. Pending tools and evidence remain due at the stated gate. A source diagnosis outside this contract requires a design revision before repair.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer |
|---|---|---|---|
| Q-S97-01 | All seven stories, all A-IDs | Keep all seven stories in S97 and allow extra time for native and reporter qualification. | Answered by the user on 2026-12-16, option A. Superseded for sprint placement on 2026-12-18 by the [S97 carry decision](../../docs/sprints/SPRINT_PLAN.md#sprint-s97-fillable-pdf-forms-and-word-issue-follow-ups). |
| Q-S97-02 | F-X242 A242-4, F-X243 A243-1, F-X244 A244-1 and A244-4 | Route the approved split-control refusal through all three public surfaces, including for an attempted signature marker on a split control. | Answered by the user on 2026-12-16, option B |
| Q-S97-03 | F-X242 provider representation, F-X244 A244-1, A244-2 and A244-5 | Use the case-sensitive `rdocx:signature:<name>` tag on a supported empty text control with a nonblank name. Use `fillable=True` in Python, `--fillable` in the CLI, and `to_fillable_pdf(...)` in Rust. | Answered by the user on 2026-12-16, option A |
| Q-S97-05 | F-X243 A243-3, F-X244 A244-4 and A244-5 | Route the approved embedded font coverage check and refusal through all public exporters. Test typing and reopening a covered character absent from initial page subsets in both viewers. | Answered by the user on 2026-12-16, option A |
| Q-S97-06 | F-X243 local gate and F-X244 implementation start | Use the approved widget, appearance and structure provider gate in F-X243, with independent review and integration before F-X244 starts. | Answered by the user on 2026-12-16, option A |
