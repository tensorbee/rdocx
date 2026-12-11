# F-X396, implementation, pass 1

**Reviewed**: Full working diff on work/f-x396-codex at Base e900baf55c4a7f73c4ab5c5222b36420fa92e406. Three files, 237 insertions and 3 deletions. Production is one changed match arm in rtf.rs, followed by three new existing-module tests. The other changes are the named HLD10 RTF paragraph and HLD14 story definition. Read the current approved contract through Q943, worker acknowledgment/progress, canonical microscope command and matching generated adapter before assessment.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. This is an implementation review, not feature completion, integration, a dependency-prefix checkpoint or final acceptance.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

## Source and behavior assessment

The current rtf.rs is SHA256 e3e972afb307779567442714d27f752baa4cbe35dd6f432e4db5abb69d2fa185. The whole production inverse is exact: changing the new minus arm at `crates/rdocx/src/rtf.rs:2806` back to the original empty arm recovers the complete qualified baseline63272966 source with identical tests. Removing the appended test insertion, including its separator newline, recovers the actual Base file. The current three changed files equal the authenticated fixed snapshots.

The new arm calls the same append_unicode path as the neighboring mapped controls, with U+00AD. It adds no parser, special-case state, signature, dependency, feature, trait, generic parameter or forwarding helper. The dispatcher at `rtf.rs:2725` still discards skipped destinations and consumes pending Unicode fallback before dispatching a symbol. The earlier pending-surrogate check at `:2780` remains before the new append. Existing append_unicode at `:3467` retains its flush, active Body formatting, ListText collection and unsupported-destination diagnostic policy. The change introduces no new indexing, arithmetic or unwrap. Existing state invariants and error paths are unchanged.

Public byte input at `rtf.rs:53` uses Parser::parse/project. The path input at `:58` delegates the bytes to that same public reader, with its existing I/O policy. The writer at `:85` and the actual SoftHyphen output arm at `:1190` are unchanged. Imported U+00AD is normal text, as the approved contract requires, rather than a new model variant or field projection policy. No lower XML reader, Field normalizer, physical run inventory or exporter implementation changed.

## Acceptance evidence assessed individually

| Contract | Examined deciding assertions and actual observations |
|---|---|
| A1 | `rtf.rs:4495` tests zero, one, repeated and neighboring controls, escaped literal backslash-minus, the actual nested bold run and surrounding ordinary text. The fixed raw output records A/soft/B, repeated soft characters, the expected neighboring Unicode values, a bold-only soft-hyphen run, and unbold surrounding text. The path case at `:4544` uses temp_dir, actual open_rtf and DOCX reopen. Its exact full text passes. The original uncompiled nonportable path proposal receives no runtime credit |
| A2 | The same body reaches the real fonttbl, starred unsupported destination and ListText paths. Its font diagnostic at `:4566` is compared as a complete diagnostic, including actual byte offset21, destination and message. Fixed output has that diagnostic, no font-table body leak, no starred-group text leak, and actual inferred list numbering while visible body remains X. Literal and neighbor controls reject blind replacement or a raw control bypass |
| A3 | `rtf.rs:4607` compares uc1 one-scalar versus uc0 two-scalar results. Both reach the expected exact U+00AD strings with empty diagnostics. The actual pending-surrogate input retains Error::Rtf offset18 and the exact earlier interruption message before the final collector. This distinguishes fallback consumption from active optional-symbol decoding |
| A4 | `rtf.rs:4640` constructs a normal checked Simple Field with the three actual no-break/soft/tab kinds, installs it through Native APIs, saves and reopens DOCX, and checks the actual parsed Simple form/cache before exporting. The same operation checks the original source model, encoded control counts, imports those exact RTF bytes, verifies empty reader diagnostics, saves/reopens the imported document and finally requires full A/U+2011/U+00AD/TAB/B. Captures precede import and the final assertion, so the old and mutant failures retain their real writer inputs and outputs |
| A5 | The drop image M1 is byte-identical to the actually compiled pre-fix baseline with all three genuine semantic failures. This is explicit reuse of that producer, not a newly executed M1. M2 changes only U+00AD to U+2011, freshly compiles and has a positive exact catalogue, then fails the final Field readback assertion at `:4722` with two no-break hyphens. Its setup, Simple owner, source save/reopen and encoded-writer checks all precede that semantic failure. The entire fixed source is restored exactly, then restored CHECK and the same Field body pass |

The baseline's three independent bodies each actually failed after the named substantive observations. Fixed CHECK/build and all three exact catalogue/body pairs pass. This is not an inference from aggregate counts. Inspected their actual requests, results and raw stdout/stderr, including the failure collectors, exact catalogue membership and first mutant assertion. Every per-command before/after source guard matches within its recorded epoch. The restored Field body actually invokes current Cargo, records a new compilation and passes. Its restored artifact record is an opaque actual-compiler descriptor, not a claim that old binary bytes were retained.

Independently opened the retained data DOCX captures, matched each word/document.xml to its exported ordinary XML companion, and found one qualified fldSimple with exactly one each of noBreakHyphen, softHyphen and ptab. The FIXED/M2/RESTORE input DOCX values are identical. Their three RTF outputs are the same97bytes, containing one each of the three expected encoded controls, and all writer diagnostic captures are empty. The fixed and restored import results include U+00AD while M2 returns U+2011 at that position. All nine named files authenticate against their descriptors. The baseline captures establish the original importer omission on the same normal writer route. No retained output-DOCX file or native Word provenance is claimed.

## Authentication and scoped checks

Read HANDOVER first for each packet and authenticated every named ordinary member against its manifest:

| Active F396 worker scratch packet | Ordinary members | Manifest SHA256 |
|---|---:|---|
| F-X396-fixed-source1-20261125 | 10 | 14847e5226858ab48d52b2de3ed331fc4bf14a2bc9ae99d3ba8c8fb794f569e7 |
| F-X396-baseline-run1-20261125 | 41 | aac9af334fc7dbf79dd31b367c8ff70fb1730a878ace25a7eec58908e77390ef |
| F-X396-green-mutation-run1-20261125 | 72 | fc29f0ecaf5c552e633f8d6e0441298add998a95b879cfd8ac30ce87c4923ca9 |
| F-X396-mutation-recipes1-20261125 | 9 | a27f1166463ce40baa56d988973ebad653ca78c5cf50c1a41d64b38175b24a23 |
| F-X396-scoped-gates1-20261125 | 11 | a765bb3487719d07710b14f7d634bed9f220c2060a354538f79905b2ebe39d23 |
| F-X396-cheap-gates1-20261125 | 8 | aad4466784f5f264d376b9b1b18b2e05e767635bef6db24b3e8b2949a10682ee |

Each row excludes its manifest file. All reads were ordinary source, document payload or documentary evidence. Test executables and live target contents were neither opened nor executed by this reviewer. The compiler descriptors were consumed as inert data only.

The ended scoped packet records strict rdocx all-targets/all-features Clippy with denied warnings, locked/offline/jobs2, actual exit0, followed by full formatting check exit0. Raw logs and source guards agree with current e3e source and both HLD pins. The cheap packet records prose0, adapter check0 and diff check0 and remains applicable. No gate was rerun for this review.

The HLD10 current intent at `docs/hld/10-bindings-spec.md:2227` accurately describes normal U+00AD import under the shared Unicode/destination/fallback policy. The HLD14 F396 definition at `docs/hld/14-development-backlog.md:12350` retains original Q894 attribution and the final joint readback obligation. Current HLD10 SHA256 is 2b992554a53d6c844e30f657db3a99279982a5ee0322ce02ab5084e2a7f36d0c and HLD14 is 30584f721d544dc39d4debc88f42a311ee1183a8943d41b30afc95096fb159e4. No shared delivery total or source ownership change is inferred from these intent edits.

## Not found and remaining limits

Correctness, contract, panics, OOXML/preservation, test sensitivity, structure, public signatures and bounded HLD consistency produced no finding. The normal builder/save/reopen route remains the XML producer. No unsupported OOXML placement or raw-input API was added, and the writer, unknown XML handling and ordinary field-character policies stay unchanged.

The accepted finite proof covers this one RTF reader arm and the named A1-A5 local obligations. It does not certify every RTF grammar/destination, native application parity, unrelated exports, installed bindings or rendered layout. No full workspace suite, external RTF oracle, native Word, Python/WASM/CLI union, schema union, seven-sample/hash49 gate, strict final SemVer/package/hosted CI, final joint integrated F349/F396 replay, full verify, sprint review or close/release gate was executed or waived by this pass. Historical prospective records remain historical. This report grants no feature completion or formal LOCAL provider status.

Review ended. Return to INT for normal verification reconciliation and preparation coordination. No source or other non-review file was modified by this reviewer.
