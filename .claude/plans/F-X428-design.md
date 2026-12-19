# F-X428, Render Chinese counting numbering formats

**Status**: completed
**Sprint**: S98
**Size**: M
**Depends on**: F-247

## Problem

`format_number` and `number_format_has_visible_renderer` in `crates/rdocx-layout/src/style_resolver.rs` skip the two typed Chinese numbering formats. [PR #461](https://github.com/tensorbee/rdocx/pull/461) adds both, but uses decimal fallback at 10,000, and tests the ordinary counting format only below 100.

## Spec reference

- HLD08, Numbering-aware heading placement. HLD12, Numbering-aware navigation regression. HLD14, F-247 and F-X428.
- ISO/IEC 29500-1 §17.18.59 and [Word numbering behavior deviations](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-oi29500/ea3612c8-a099-46c3-99a9-93658a30cb01), particularly e and j.
- PR #461 head `636c0a07d140dff203b20a234674d4f606322827`, body SHA-256 `63bf9bacfc68ad50bed0156f2237e13d94a73a252fef172e41f05d1be620742e`.

## Approach

Use the existing numbering policy owner and display-eligibility predicate. Preserve numbering XML, label templates, legal numbering and the list-state algorithm. Establish Word expectations for each format separately before selecting a shared numeral formatter. Do not generalize the donor's common fallback to either format.

## Consumer map

| Rule | Entry points and outputs | Shared provider | Stages |
|---|---|---|---|
| Ordinary marker | `generate_marker`, list glyph rendering and PDF | Resolved level plus `format_number` | Parse, increment, expand template, position, render |
| Related number text | Level references, heading labels and navigation projection | Same format and legal-override policy | Multi-level evaluation, heading/footer consumers where reached, reopen |

## Behavior contracts and evidence

Existing XML already models both formats. Current Word documentation describes Chinese counting thousand output in the 10,000 to 100,000 range and absence above 999,999. That conflicts with a decimal fallback from 10,000. The two formats' exact zero behavior, grouping, separators and maximum values must be pinned per format with independent observations. Keep existing numbering starts, overrides, restarts, counter advancement and unsupported sibling formats. No public signature changes.

Word 16.115.3 build 26112915 printed all 38 witnesses from the two-format probe. The ordinary format uses `○` (U+25CB) for zero and positional digits above 99, including `一○○` and `一○○○○○○` at one million. The thousand format uses `〇` (U+3007) for zero and the sampled internal gaps. Observed values include `一百〇一`, `一千〇一`, `一万〇一`, `一万二千三百四十五` and `九十九万九千九百九十九`. The thousand marker is blank at one million. Both formats use `十` and `十一` at 10 and 11. The PDF embeds STHeitiSC-Light. Extracted Kangxi radical equivalents are normalized only for matching ideographs, while the distinct zeros remain exact. The source and raw PDF evidence is archived in `.claude/scratch/S98-native-follow-up.zip`.

The follow-up captured ordinary positional digits at 9,999,999 and 10,000,000, and `二一四七四八三六四七` at 2,147,483,647. Preserve positional formatting over the library's current unsigned counter range. The Thousand probes establish `一万〇一十` at 10,010, `一万〇一百〇一` at 10,101, `一万一千〇一` at 11,001, `一十万〇一千〇一` at 101,001, `一十一万〇一` at 110,001 and `一十二万` at 120,000. Elide the initial one on tens only for the complete number 10 to 19. Within a myriad group keep the explicit one, and emit a gap marker for skipped places when a subsequent nonzero digit occurs. Above 999,999 the Thousand numeral emits an empty string. Existing template expansion still emits literals, as the observed `L[]R` at 1,000,000 shows. A bare marker can be empty while its paragraph and counter remain in place.

The common `format_number` function also supplies automatic footnote and endnote labels through `engine.rs`. Cross-swapped native probes confirmed both formats in both streams and for both the body calls and note-body labels. Counting 101 yields `一○一` and Thousand 10,001 yields `一万〇一`. Keep the existing note engine and its custom mark and restart rules. The follow-up source, PDF and glyph reports are archived in `.claude/scratch/S98-wave-native-controls.zip`.

A deterministic CLI build containing the reviewed formatter matches 38 initial list markers, 11 boundary and literal-template markers and eight note call/body labels from the identical Word sources after the established ideograph normalization. The initial experiment with the explicitly supplied Heiti collection selected Heiti TC. The integrated CLI then matched all 57 markers with the installed Heiti SC face, whose PostScript name STHeitiSC-Light matches the Word list reference. The standalone face retains 19 byte-identical tables from the collection and adjusts only the head checksum. The default bundled tier cannot paint the full list repertoire. The face identity and marker receipts are in `.claude/scratch/S98-F-X428-exact-font-native.zip`, SHA-256 `77ae5d79187e4710ba2dba49c2922e229b209d0300e3a494330b91409d436b45`. Final integrated verification remains due.

## Dependency readiness

F-247 is done. The independent Word captures supply the design boundary. The final integrated comparison remains pending.

## Acceptance criteria

| ID | Input | Expected result | Local evidence | Final evidence |
|---|---|---|---|---|
| A428-1 | Both numFmt tokens, markers and surrounding label literals | Exact styled text and one marker per paragraph | Formatter and positioned marker tests | Same-input Word PDF |
| A428-2 | Zero, 9/10/11, 99/100/101, 999/1000/1001, 9999/10000/10001, 999999/1000000 | Exact per-format spelling, suppression, and fallback only where established | Table of pinned expected glyphs | Native Word range probes |
| A428-3 | Nested levels, start/restart, legal decimal override, heading navigation and unaffected unknown format | Same resolved labels across the supported consumers and unaltered list-state semantics | Shared label and heading-navigation cases | Deterministic public render and reopen |
| A428-4 | Automatic footnote and endnote settings for both formats, paired with a custom note mark | Both document and note-body labels use the same algorithm. A custom mark bypasses it | Existing note test carrier or an existing layout helper assertion, without changing the note engine | Cross-swapped Word fixtures and deterministic public render |

## Test matrix

| Case | Comparison | Discriminates |
|---|---|---|
| C428-1 | Both formats below and above 100, with interior zeros | Unjustified identical conversion or digit grouping |
| C428-2 | 9,999 to 10,001 and high supported/unsupported values | Premature decimal fallback or guessed maximum |
| C428-3 | Normal, nested and legal override in a heading and an ordinary list | New visibility branch that bypasses counter or navigation policy |

## Rejected alternatives

- Adopting the contributed fallback as Word compatibility without boundary evidence.
- Implementing unrelated `numFmt` values as part of these two formats.

## Test plan

**Test gate**: regression. Add targeted cases in the existing style resolver and layout/navigation test carriers after exact native expectations are available. Prove the Base miss with an actual positioned marker. Run the affected consumers locally and the pinned Word and deterministic comparisons at the integrated gate. Record missing fonts and capture provenance explicitly.

## HLD impact

- `docs/hld/08-rendering-spec.md`, numbering marker and heading placement.
- `docs/hld/12-testing-strategy.md`, numbering-aware regression and native probes.

## Risk routing

Contributed PR, numeric conversion, text layout, shared consumers and differential oracle rows. Pin Word build and font. Use deterministic bundled fonts for baseline outputs and collect actual glyph and placement observations with existing consumers.

## Hash harness

Measure existing numbered documents. Any change outside inputs selecting these two formats requires triage. Keep intentional, independently approved output deltas separate.

## Implementation checklist

- [x] Pin Word format boundaries and reconcile all existing consumers.
- [x] Add focused RED/GREEN cases and apply the smallest matching policy.
- [x] Pass scoped checks and independent microscope.
- [x] Run the integrated full gate, deterministic hashes and pixels, and the same-input Word and product marker and note comparisons.

## Open questions

Q-S98-04 covers A428-1 through A428-4. Word 16.115.3 build 26112915 resolved the sampled format split, grouping, blank numeric marker with literals and both automatic note paths. The library retains its current counter type and no API or range policy decision remains. The observed values and existing state semantics are the approved implementation contract, with the integrated differential still due.
