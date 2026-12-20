# F-X432, Resolve Office font discovery and family matching

**Status**: completed
**Sprint**: S99.1
**Size**: L
**Depends on**: F-X431

## Problem

The reporter observes Mac Office Calibri/Cambria fallbacks and many Arial and Symbol substitutions on Windows. A family name in the PDF does not prove use of that physical face.

## Spec reference

`docs/hld/03-architecture.md`, Immutable font base and retained cache ownership. `docs/hld/08-rendering-spec.md`, Native Office font consumption. `docs/hld/12-testing-strategy.md`, Embedded font acceptance. `docs/hld/14-development-backlog.md`, F-X432.

## Scope amendment

The user deferred native Windows qualification and Windows-specific fixes to
S114 (F-X439). S99.1 acceptance for this story is the Mac lane. Published
Windows measurements remain historical baseline evidence.

## Best-effort close decision

The delivery boundary is the verified Mac Office font discovery fix. Actual embedded faces must match on the local control and deterministic bundled output must stay byte-identical. The full Mac family match rate and score delta move to F-X437 in S99.2.

## Approach

Trace FontManager::new, resolve_font_inner, resolve_font_for_text and Word symbol lookup in crates/oxml-layout/src/font.rs. Isolate source discovery, family candidate choice and glyph coverage. Restrict the change to the ordinary Word system-font path while auditing shared manager callers. Treat installed Office font access and visible Windows substitutions as separate measured causes. Use licensed fonts only on local hosts. Keep the immutable font base and the caller-owned directory precedence.

For the isolated macOS discovery change, add the doc-hidden cross-crate
constructor `oxml_layout::FontManager::new_for_word() -> Self`, called by
`rdocx_layout::Engine::new()`. All existing public signatures and the
CLI interface stay compatible. On macOS with system fonts enabled, cache a
Word system font database cloned from the existing normal database. Load
the known Calibri and Cambria faces from Microsoft Word's installed bundle
in the system tier, checking the standard application location and the
user Applications location in that order. An incomplete standard bundle
does not hide installed user-bundle faces. Missing or unreadable files
leave normal system and bundled fallback available. The Cambria collection
also supplies its Cambria Math face to the same Word-only system database.
Direct Engine aliases retain the existing exact-family-first rule, so a
newly discovered exact face can satisfy a request before the alias fallback. No font bytes are
copied into the release. Keep caller and document-embedded font precedence,
deterministic constructors and the shared PowerPoint system manager
unchanged. Other platforms use the existing database path. Windows
selection is tracked separately in F-X439.

Local Word 16.115.3 (16.115.26112915) supplies `Calibri.ttf` and
`Cambria.ttc` in its app bundle's `Contents/Resources/DFonts`. The
locked fontdb 0.23.0 `Database::load_system_fonts` scans macOS system,
user, network and downloadable font locations. It does not enumerate that
Office bundle directory. Its Windows branch scans the system and user
Windows font directories. The source inspection establishes the macOS
discovery gap for bundle-only faces. Windows face selection and glyph
coverage still require a runtime discriminator.

The released arm64 CLI 0.18.0 rendered an ordinary one-page control in
accepted and tracked views with the same binary. It used Carlito and Caladea
for Calibri and Cambria with both font modes. Arial and Times New Roman
selected their physical system faces when system fonts were enabled, and
Liberation Sans and Liberation Serif in bundled mode. This local result
reproduces the Office bundle discovery gap and provides an unaffected
system-face control. It does not reproduce the reporter's Arial and Times
substitutions on their Mac.

To regenerate, create a Letter document with one ordinary Latin paragraph
each in Calibri, Cambria, Arial and Times New Roman. Change only the first
paragraph between the original and edited documents. Compare with a fixed
author and timestamp. Render the resulting DOCX in each CLI view with and
without `--system-fonts`, on the same executable, and inspect embedded
families with `pdffonts`.

The ordinary development input with SHA-256
`7e405bc8f265c79f1375141cdcdff2924621db66fb88a7e129c78252ffcc8217`
confirmed the same result against its publisher-supplied Mac Word PDF
(`adab2829bc0f8e9793cd90dd129748a169c72c0f728f89fd4b15203b00a2a576`).
Both artifacts were retrieved by the F-X431 pinned manifest and verified
before use. Word embedded Calibri. Both 0.18.0 font modes embedded Carlito.
All three PDFs were one page. The two source files and generated outputs
were removed after recording their results.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| System font selection | CLI convert and layout with --system-fonts, Document::layout and layout_with_options | FontManager and existing Word diagnostics | Discovery, requested family, physical selected face and emitted glyphs |
| Caller-font PDF export | `Document::to_pdf_with_fonts` and `Document::to_pdf_with_fonts_and_options` | Caller and embedded fonts over the selected Word fallback policy | Bundled default, explicit system choice and empty caller parity |
| Other consumers | Bundled Word layout, explicit directory, shared PowerPoint font manager | Current default, caller and bundled tiers | Fallback, no-feature, unchanged deterministic layout |

## Behavior contracts and evidence

| Surface | Exact behavior | Primary source | Discriminating evidence |
|---|---|---|---|
| Family covered and absent | A discovered requested family and style wins for covered text. Missing families and unsupported glyphs use appropriate existing fallbacks. Match resolution and embedded resource identity. | crates/oxml-layout/src/font.rs resolve_font_inner and resolve_font_for_text | Known-face Latin, missing-glyph mixed text and absent family |
| Symbol and cache | Compare the same requested Symbol run and the current symbol encoding path. Word reconstruction preserves characters and symbol paint. Keep independent caller font inventories scoped. | resolve_word_symbol_text and FontManager::new | Native Word PDF plus repeated fresh and warm paths |
| Caller-font fallback | Default PDF export uses bundled fallback in all hosts. An explicit system-font option adds the system tier where supported. Caller and embedded faces retain priority. | `Document::layout_with_font_policy` | Same-options PDF bytes with an empty caller list and embedded caller face with a populated list |

## Dependency readiness

F-X431 passed its reviewed local benchmark checkpoint at `c783d8dae`.
Its accepted and tracked diagnostics and explicit Office directory control
isolate macOS bundle discovery. The Mac patch and paired tests are the relevant local evidence. Windows font verification belongs to F-X439.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Office Calibri/Cambria and Arial/Times control | Record discovery separately from style matching. Native controls show installed face where supported and expected fallback otherwise. | Word layout and PDF | Stable licensed or bundled alias stand-ins for deterministic logic | Mac Office inventory and actual PDF traces |
| A2 | Mac Office-face and bundled output | Verify Calibri and Cambria in the system-font PDF and byte-identical bundled PDFs on the pinned local case. | Word system font mode | Same-input accepted and tracked PDF face and byte checks | Local native CLI evidence. F-X437 owns the full corpus. |

## Test matrix

| Case | Modes or state combined | Expected observation | Wrong implementation rejected |
|---|---|---|---|
| C1 | Office Calibri/Cambria and Arial/Times control | Stable licensed or bundled alias stand-ins for deterministic logic | Record discovery separately from style matching. Native controls show installed face where supported and expected fallback otherwise. |
| C2 | Mac Office-face and bundled output | Same-input accepted and tracked PDF face and byte checks | Verify Calibri and Cambria in the system-font PDF and byte-identical bundled PDFs on the pinned local case. |

## Rejected alternatives

Preserve the published measurements and independent Word checks. A synthetic reduction or a product-only score cannot qualify a publisher cohort.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | A1 `word_office_bundle_fonts_use_a_separate_system_database` and paired native CLI face control | Exercise an absent bundle and a synthetic bundle with an existing licensed fallback as test input. Actual Mac Word bundle faces appear in Word CLI rendering without selecting them in bundled mode. |
| final sprint | differential | A1 Mac Office inventory and actual PDF traces | Record discovery separately from style matching. Native controls show installed face where supported and expected fallback otherwise. |
| local scoped | regression | A2 Office-face and deterministic fallback PDF witness | Verify Calibri and Cambria in the system-font PDF and byte-identical bundled PDFs on the pinned local case. |
| S99.2 | differential | A2 Full Mac corpus family match rate and layout changes | F-X437 owns the 30% Mac baseline improvement and full-corpus evidence. |

**Test gate**: reproduce Mac Office font substitutions on an ordinary control. Verify actual Calibri and Cambria selection with system fonts and byte-identical bundled controls in accepted and tracked views. F-X437 owns the full-corpus results.

Integrated verification checks `pdf_with_caller_fonts_falls_back_to_the_fonts_to_pdf_uses`
for identical bytes with an empty caller list in both default bundled and
explicit system mode. PDF export uses the shared Word font policy so the
system-only discovery remains behind the existing option.

## HLD impact

`docs/hld/08-rendering-spec.md`, Native Office font consumption and established fallback precedence.

## Risk routing

Layout and text shaping, shared semantic behavior, the additive doc-hidden
entry on a published crate and external oracle. Bundled digest check,
`cargo test -p oxml-layout --no-default-features`, paired native physical-face
checks, and final oxml-layout release dry run and archive size verification
cover the applicable riders.

## Hash harness

Unchanged for unaffected inputs. Any intentional affected deterministic delta requires a scoped declaration and separate causal commit.

## Implementation checklist

- [x] Measure installed candidate availability. Pin family and coverage witnesses. Fix the first attributable selection error. Compare family diagnostics and PDF faces and keep bundled controls unchanged.
- [x] Retain compact restart-safe provenance and remove regenerated local artifacts after recording evidence.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| none | All | Approved sprint scope and thresholds already determine the product intent. | Exact case contracts and unavailable oracle evidence remain due where named above. |
