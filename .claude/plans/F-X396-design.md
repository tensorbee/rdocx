# F-X396, Preserve optional hyphens during RTF import

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-176, F-177
**Test gate**: regression

## Problem

Q-S961-INT-894 exposes an existing Native RTF reader loss, independently classified in F-X349-parsed-native-frontiers-pass-1. The writer emits SoftHyphen as the optional-hyphen control at crates/rdocx/src/rtf.rs:1190. Reader control_symbol at :2806 discards that control without text or a loss diagnostic. The RTF file SHA256 is46f3a906c5bcde37048f345133fc1b64aa0b955e3b5fa2fe96deb95485a7cf51, unchanged at F349's claim Base. F349's failed Simple readback does not prove a new field exporter loss. Its local RTF stream was not captured, so that particular emitted route is source-supported until a same-operation trace is retained.

The current publication contract requires supported text and stable reporting for lossy skips. This story owns preserving the optional-hyphen character, not changing the field projection or reducing its U+00AD expectation.

## Spec reference

- docs/hld/10-bindings-spec.md, Native Rust RTF import/export paragraph beginning Native Rust callers can import RTF, supported text, RtfReadResult diagnostics and Error::Rtf.
- .claude/plans/F-176-design.md, Requirements and loss reporting, lines19-22/46-51/99-100.
- .claude/plans/F-177-design.md, supported writer content and loss reporting, lines17-20/62-66/89-96.
- docs/hld/14-development-backlog.md, F-X396 and Q894 optional-hyphen preservation.
- docs/hld/04-opc-and-packaging.md, staged document publication and preserved existing XML writer policy. This reader constructs normal text through the existing builder, adding no XML placement or raw XML API.

## Approach

Replace only the empty minus-control arm in existing Parser::control_symbol with the same existing append_unicode(offset, character) path used by nonbreaking space and no-break hyphen, selecting U+00AD. The concrete existing signature remains fn control_symbol(&mut self, offset: usize, symbol: u8) -> Result<()>. No public or private signature addition, module, file, generic, trait, feature or dependency is needed.

append_unicode already flushes pending state, retains UTF8 output accounting, applies current run/paragraph formatting, emits active Body text, retains ListText characters and reports Unicode drops for other destinations. Reuse that exact policy. Keep the existing token dispatcher, Unicode fallback consumption, surrogate interruption check, destination selection, control words, escaping and error order unchanged. A literal escaped backslash followed by a hyphen remains those literal characters. Unicode fallback consuming a control symbol must not emit a second character.

The imported value is normal text U+00AD, consistent with neighboring controls that map to Unicode text. This is an intentional pre-1.0 behavior repair for RTF input. It does not change ordinary CT_R::content_text, native SpecialCharacter extraction, F349 field semantics, RTF writing or Python/WASM/CLI exposure. Native byte/path public signatures and report types remain unchanged.

## Consumer map

| Rule | Existing entry points and outputs | Shared policy | Stages |
| --- | --- | --- | --- |
| Optional-hyphen decoding | Parser::control_symbol, append_unicode, append_text | Same destination/format/fallback accounting as mapped Unicode controls | Read and materialize |
| Native import | Document::from_rtf_bytes, Document::open_rtf, RtfReadResult.document/diagnostics | Path reader delegates to same parser, no new path policy | Text, diagnostics, DOCX save/reopen |
| Field-export readback | Existing Document::to_rtf_bytes output from a normal Simple Field with typed no-break/soft/tab payload | Writer unchanged, reader preserves all three characters | Actual encoded output, import, text and diagnostics |
| F349 integration | F349 same-operation Simple paragraph encoded-control trace and full decoded-character obligation | F396 owns shared importer defect, no F349 parser patch | Final joint replay on integrated source |

## Behavior contracts and evidence

| Surface | Exact contract | Current source | Proof |
| --- | --- | --- | --- |
| Active text | A optional-hyphen B imports as A U+00AD B, not AB or A-B | control_symbol/append_unicode | A1 |
| Context | Formatting/nesting and current destination policy remain, no leaked text from unsupported destinations | append_unicode3467-3492 | A2 |
| Unicode fallback | One skipped fallback symbol contributes no second character, uc0 contributes both real characters | existing dispatcher and unicode_control | A3 |
| Loss/error reporting | Mapped Body control is retained, unsupported-destination loss uses existing diagnostic policy, malformed context retains Error::Rtf | control_symbol2779/append_unicode | A2/A3 |
| Export/import | Genuine normal Simple Field RTF output retains no-break, soft and tab on import, exact U+00AD remains required | write_run_content1186/Native import | A4 |
| API/compatibility | No new signature or binding. Existing optional-hyphen import gains one Unicode scalar per active control | Native facade/HLD10 | A1-A4 and final SemVer union |

Numeric conversions and new XML grammar are inapplicable. Existing offsets remain input-byte offsets. No source quota, rendering tolerance, font baseline or measured performance promise is introduced.

## Dependency readiness

F-176 and F-177 are done in BACKLOG at the reviewed existing Native RTF reader/writer. F396 requires no F349 product API. Its genuine Simple-field writer input can be constructed through existing normal Field/run/paragraph APIs and the current writer. F349 and F396 share a final same-operation export/import assertion, not an implementation dependency or an excuse to claim the reader fixed early. Claim rechecks current source and completed provider statuses.

## Acceptance criteria

| ID | Input/setup | Expected observation | Consumers/local evidence | Final evidence |
| --- | --- | --- | --- | --- |
| A1 | Zero, one and repeated optional controls in active ordinary/nested formatted text | Exact U+00AD count/order, surrounding text and formatting retained, known control not silently lost | New existing-module reader_optional_hyphen_preserves_text_and_context, actual Base RED and fixed GREEN | Full integrated union |
| A2 | Body versus ListText/unsupported destination, neighboring mapped symbols and escaped literal backslash-hyphen | Same mapped-Unicode destination policy, no body leakage, appropriate stable diagnostics, literal controls unchanged | Bounded same-input current reader controls | Full import/export suite union |
| A3 | uc1 Unicode U+00AD with optional fallback, uc0 real extra symbol, malformed pending surrogate interruption | Exact one/two scalar behavior, no duplicate fallback or changed earlier Error::Rtf | New reader_optional_hyphen_keeps_fallback_and_error_policy plus existing Unicode controls | Full integrated union |
| A4 | Actual normal Simple Field containing no-break, soft and tab, exported through current writer | Captured same-operation encoded controls and imported full text including U+00AD, report retains every actual drop, DOCX save/reopen retains characters | Existing-module/public Native regression, source-bound raw RTF and values | Joint F349/F396 field readback replay on final integrated source |
| A5 | Exact source restoration and meaningful compiled drop/wrong-character sensitivity | Actual semantic assertions fail on each meaningful variant, fixed source restored, scoped gate and zero-finding independent microscope | Existing carriers only | Strict SemVer union and unchanged49 baseline check |

## Test matrix

| Case | Combination | Distinguishes |
| --- | --- | --- |
| C1 | A\-B, repeated controls, bold nested group | Silent omission, ASCII substitution, wrong run association |
| C2 | Supported/unsupported destinations and escaped literal backslash plus minus | Blanket raw replacement or destination bypass |
| C3 | uc1 versus uc0 and pending surrogate | Fallback double emission or earlier error reordering |
| C4 | Normal Simple-field export with all three actual special kinds, import and DOCX reopen | Scalar-Complex-only proof or a reduced decoded expectation |

No exhaustive Cartesian sweep is needed for a one-arm change. No native Word or external RTF oracle claim follows from internal round-trip results. Final external/application riders stay in the sprint union.

## Rejected alternatives

- Keep silent omission or merely lower F349's expected text. This violates the preservation/diagnostic contract and loses the requested scalar.
- Add an F349-only importer workaround. The defect is shared RTF reading and needs its own accepted scope and tests.
- Introduce a new parser, switch or model field. The existing Unicode appender already owns the required policy.

## Test plan

The sole test gate is regression. Use existing crates/rdocx/src/rtf.rs tests and existing crates/rdocx/tests/regression_test.rs only if a public case needs that carrier. No new test binary or source file. First current-source scoped CHECK, fresh exact catalogues and identical semantic Base RED/fixed GREEN. Reuse actual unaffected controls, run only the bounded Unicode/destination/literal/field cases earned by this arm, then meaningful compiled sensitivity and exact restore. Complete F-ID scoped fmt/clippy/prose/adapters and full independent microscope before normal prepare/integrate. Whole Native/export/workspace suites, external oracle/application and final hash/semver checks run once in the integrated union.

## HLD impact

- docs/hld/10-bindings-spec.md, existing Native Rust RTF import/export supported-text and loss-diagnostic paragraph, state optional-hyphen U+00AD preservation under the existing destination policy.
- docs/hld/14-development-backlog.md, F-X396 story definition, current intent and linked Q894 ownership. INT registration already supplies the definition and completion confirms consistency.

## Risk routing

Parser/serializer and shared semantic behavior rows apply. Read HLD04/06 preservation/sequence guidance before editing, keep all existing XML creation through the normal builder, preserve destination/fallback/error boundaries and compare actual Native text/diagnostics/save-reopen. Public behavior changes without a signature addition, so retain strict final SemVer and package/installed union. Completion metadata checks apply after status changes. No new raw XML, release, layout, font, Source-authority, file/module or dependency surface is introduced. External/application oracles run only at the final union under the canonical differential-testing rule.

## Hash harness

Expected49entries and seven samples unchanged, since writing and existing sample inputs are unchanged. An observed imported optional-hyphen sample delta requires explicit reviewed attribution before acceptance. Never re-record a baseline.

## Implementation checklist

- [x] Re-pin current Base, read scope/provider status and preserve initial current-source RED.
- [x] Reuse append_unicode for only the minus control and preserve all dispatcher/destination/error policies.
- [x] Pass A1-A4 local controls with actual expected scalars, diagnostics and same-operation field bytes.
- [x] Complete compiled sensitivity, exact restoration and bounded HLD updates.
- [x] Earn scoped checks and full independent microscope.
- [x] Prepare the reviewed sprint-final-acceptance handoff.
- [x] Integrate the reviewed feature through INT and retain final sprint acceptance debt.

## Open questions

Q894 is answered by standing user authority to fix every S96.1 finding and INT's preservation recommendation. Map the known control to U+00AD through the established Unicode route. No public API or product choice remains. The earlier draft required independent contract closure and source/provider recheck before approval or claim. Those local prerequisites and implementation checks are now satisfied as recorded below. Final sprint acceptance remains pending.


## Q-S961-INT-898, name the actual parser receiver

Register under S96.1 F-X396 from shared-contract pass1 N1, zero defects, zero smells and one nitpick. Correct only the two receiver citations from Reader to the actual private Parser. Preserve every algorithm, signature, acceptance, scope, status and unperformed gate. This normal naming successor requires affected assessment before approval. NextQ899.

## INT adoption after shared contract closure

INT fully read shared pass2, zero defects, zero smells and zero nitpicks, and adopts Q894 preservation plus Q898 naming under standing user authority. The complete A1-A5 contract and dependencies are approved. No implementation, runtime, provider completion or final acceptance is claimed. Source and dependency readiness are rechecked at claim.


## INT current claim readiness and source ownership, 2026-11-25

F176 and F177 remain done in BACKLOG. Current rtf.rs SHA25646f3a906c5bcde37048f345133fc1b64aa0b955e3b5fa2fe96deb95485a7cf51 matches the approved contract. F349 is integrated with its genuine LOCAL checkpoint and all named final debt retained. This supplies current existing APIs, not a new formal dependency or an executed F396 pass.

F395 explicitly stopped product writes while its Q936/Q940 namespace contract is pending. This claim uses that released writer slot beside F397's exclusive document.rs work. F396 owns rtf.rs and its existing internal test module, with the listed HLD10 RTF paragraph and INT-coordinated HLD14 story intent. It does not edit document.rs, lower text.rs, HTML/EPUB/ODT code or the Native regression entrypoint. All local public byte/path/field readback cases can use the existing RTF module test carrier. No new source file or test binary. F395's later RTF diagnostic adapter must wait for clean F396 integration and current-source reconciliation.

The worker must acknowledge current WORKFLOW S96.1 implementation ruling, sole approved plan and source ownership before editing. Use its own target and request the single compiler lane, currently held by F397's finite first-fix batch. Full/native/hash/SemVer and final joint F349 readback remain pending.


## Q-S961-INT-943, keep the RTF path fixture portable

Register under S96.1 F-X396 from independent baseline source pass1 D1. The proposed new path test hardcodes /private/tmp at frozen rtf.rs:4547, which other supported hosts and Linux CI need not provide. A setup failure there would not qualify the optional-hyphen behavior.

INT adopts std::env::temp_dir with the same uniquely owned rdocx-s961-f396 filename, retaining the actual write/open_rtf/remove_file sequence and all byte/path/save-reopen assertions. Keep explicit single-file cleanup before handling an open_rtf Err. No dependency, recursive cleanup, parser, production or expected-character change. Preserve the original source and uncompiled status, then obtain affected clean source review before the exact baseline batch. NextQ944.


## Local implementation and sprint-final-acceptance preparation

ACK the current sole approved contract through Q943, Base e900baf55c4a7f73c4ab5c5222b36420fa92e406, and exclusive rtf.rs source ownership. Normal preparation keeps this plan approved and the feature in-progress. Production is one optional-control arm calling append_unicode with U+00AD, fixed whole rtf.rs SHA256 e3e972afb307779567442714d27f752baa4cbe35dd6f432e4db5abb69d2fa185. All three existing-module local test bodies actually pass. Native path portability follows Q943. Both approved HLD intent files are implemented and independently reviewed.

Actual baseline41-member packet aac9af334fc7dbf79dd31b367c8ff70fb1730a878ace25a7eec58908e77390ef retains three genuine semantic RED bodies. Fixed/M2/restoration72-member packet fc29f0ecaf5c552e633f8d6e0441298add998a95b879cfd8ac30ce87c4923ca9 records fixed CHECK/build/catalogues/three bodies passing, M2 freshly compiled final scalar failure, exact restoration and restored CHECK/Field body passing. M1 explicitly reuses the actual baseline producer because its whole source equals the drop image, not a newly executed mutation. Actual same-operation Simple Field DOCX/RTF/diagnostic exports qualify the full U+00AD expectation.

Scoped strict gates11-member packet a765bb3487719d07710b14f7d634bed9f220c2060a354538f79905b2ebe39d23 records strict rdocx all-targets/all-features Clippy0 and formatting0. Unchanged cheap proof aad4466784f5f264d376b9b1b18b2e05e767635bef6db24b3e8b2949a10682ee supplies prose/adapters/diff0. Independent full implementation pass1 reports0defects,0smells,0nitpicks and was adopted by INT at addd6b4c. These are local observations, not final acceptance or formal provider completion.

Pending at the final integrated union: /verify --full, all49immutable hash entries and seven samples, Native Word and applicable external/application controls, complete public/installed Python/WASM/CLI and package/schema checks, strict three-host SemVer union, hosted CI, final joint integrated F349/F396 same-operation field replay, sprint review and close-sprint gates. No baseline is re-recorded, no native parity is inferred, and no release or publication is authorized by preparation.


## Reviewed integration checkpoint, 2026-11-25

INT integrated the exact reviewed source at03869874 and consumed the validated handoff. The approved contract is unchanged. The sole plan conflict was delivery checkmarks and local preparation notes, proved by exact reconstruction of the canonical contract. HLD10 matches the reviewed worker byte-for-byte. HLD14 changes only the F396 current-intent paragraph and retains newer canonical findings. No source reconciliation or new product execution was required.

Run state is reviewed, with BACKLOG and CURRENT_SPRINT still in-progress. This is not final acceptance or a LOCAL provider completion. All named final union checks remain pending. Required post-status and return-phase policy runs each execute256 tests with7 environment errors and2 skips, exit1, without waiver. Preserved custody holds all11 worker scratch roots and175 files. The clean worker and its unused unique target were removed, with the branch retained for final review.
