# F-X344, independent composition triage, pass 1

Reviewer: Codex /root/contract_334, independent of the formal F344 implementation and bounded14 fixture author. Narrow read-only triage of the frozen fixed1 results, not a full code microscope, design approval or product acceptance. Only this report is written.

Verdict: 1 confirmed outside writer defect, 0 additional importer defects established, 0 smells, 0 nitpicks. The VT observation is an existing unrepresentable-output refusal with an incorrect unconditional admission premise in the new aggregate test, not a new shipping importer defect. Both failed test outcomes remain failed and incomplete.

## Defects

### D1, writer gives an independently plain gap the enclosing italic and strike marks

`crates/rdocx-html/src/markdown.rs:1358-1361`, `:1399-1416` and `:1511`.

The retained actual fixed1 result for s, weighted random seed335/index0, changes one ASCII space from source bits0 to imported bits6. The text and all other listed marks agree. The immutable observed Markdown itself contains this exact segment:

```text
_<del>__a&__ `c`</del>_
```

The space is inside the italic underscore pair and the del pair, while outside bold and code. Its inherited marks are therefore exactly italic plus strike,6. This is supported by an actual recorded Native import, not merely a predicted parser result. The witness log is `/private/tmp/rdocx-s961-f344-codex-evidence/FIXED1-regression_test--f344_bounded_native_witnesses_from_all14_generator_labels.log:6` and its failed actual assertion is regression_test.rs423865.

The fixture is not assigning6 to that space. The actual item inventory at `crates/rdocx/tests/regression_test.rs:423519` defines item1 as a separate physical run containing one preserved space without rPr. The s tuple at423683-423704 places only item1 between core a& bits7 and code c bits14. Unlike its earlier separators, this boundary has no item13 empty complex field and therefore no hard owner boundary. `paragraph` writes that separate gap run before the next core. The package is actually written and reopened before source.to_markdown at423818 onward. There is no supplied import template, paragraph style assignment or code-style assignment on the gap.

The actual writer determines direct marks at markdown.rs713 from the run's properties. Plain text enters its own piece at1105, and unlike a code piece it then reaches1358. A whitespace-only piece is moved to gaps and its own marks discarded at1360. Span continuation at1399 consults only the next core's marks and hard boundary. Both surrounding cores carry italic and strike, so those spans remain open across the gap. At1511 the writer emits the gap while they remain open. The code flag correctly pertains to the following c, not the gap. Thus the changed formatting is already encoded by the unchanged writer, before F344 import.

The importer follows that explicit markup. Its actual Text node collection at `crates/rdocx/src/html.rs:3935` inherits the enclosing style. The computed-style rules at4197-4200 apply em and del, and the run emission at4355-4399 preserves that style for the resulting space. The recorded code c retains14 as expected. No evidence here supports blaming six-tag pairing, HTML recovery, source-container mismatch, template inheritance or a bad expected space value.

This writer is still exact current b6398b97, outside the owned F344 html/test/HLD diff. The bounded INT recommendation is a separately registered writer repair under Q104/F370, retaining whitespace-piece formatting in the actual gap/span decision and preserving current F335/F337 delimiter, owner-boundary and code contracts. Do not change the expected space to6, filter whitespace or broaden the F344 importer to erase correctly represented em/del formatting. Registration and repair belong to INT, not this review pass.

The preserved F203 contract at `.claude/plans/F-X203-design.md:544-549` requires whitespace-only segments to stay undecorated. The writer comment at markdown.rs1301 states the same intent. This is not proved by the old F335 oracle totals: expected/read construction explicitly filters whitespace at regression_test.rs406443 and406831. The F335 D1 example at `.claude/plans/F-X335-design.md:75` itself prints a gap enclosed by HTML marks while saying it reads as written. That is evidence of the prior non-whitespace proof boundary, not independent proof of the space's marks and not an explicit waiver permitting plain spaces to gain emphasis. No old sweep is relabelled failed or complete whitespace coverage by this triage.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## VT refusal and remaining acceptance disposition

The second actual test failure is the new all335 import loop's unconditional unwrap at `crates/rdocx/tests/regression_test.rs:406911-406913`. The retained child log reports111completed chunks of200rows,22200rows with zero NON-WHITESPACE character/mark mismatches, followed by Opc InvalidXmlCharacter with code_point11 in /word/document.xml. The zero count is not full whitespace agreement or all22800success.

This is the existing XML 1.0 refusal boundary. The old source comment at406640-406642 explicitly says VT cannot occur in a physical part and adds those cases only after package open. The loop at406696-406700 routes the c=VT/run-only group into in_memory. The importer ultimately installs native output, serializes and reopens at `crates/rdocx/src/html.rs:4456-4463`. The actual OPC package reader's character guard at `crates/oxml-opc/src/package.rs:703-713` reports the observed error. `crates/oxml-core/src/xml.rs:391` excludes U+000B from XML 1.0 characters. This established target-representation refusal is not new emphasis loss or a requirement to make Word XML accept VT.

The new test must preserve the writer assertions and independently classify actual written inputs. An input whose actual written/projected text still contains forbidden VT needs an explicit existing code_point11/part refusal assertion with its row identity. A row whose written input no longer contains it must remain an ordinary accepted candidate. Original source membership in the VT-labelled family alone is insufficient to decide either outcome. No skip, changed expected letter/mark, VT replacement or blanket family refusal is justified.

Static loop arithmetic, not new execution, gives22800total rows:22260package-origin rows and540appended VT-family rows. The latter is5mark choices times3contents times6left times6right, run-only. Of those540,90have no VT in their original items at all: content x or ampersand and before/after choices0,1,5. The other450contain VT in original in-memory items and require their actual written/projected outcome checked individually. Some writer/parser whitespace behavior may change whether the illegal code point reaches target XML, so this report does not assert450refusals.

Since only22200rows completed,60package-origin rows, including the import-trade row, remain uncredited. At least those60plus the90VT-free appended rows are source-representable accepted candidates whose import results remain pending. The other450need individual actual-input/refusal disposition. The chunk containing the first forbidden output is mixed and cannot establish success or failure for its other rows. Preserve all540original writer assertions, the exact111successful chunk observations and the actual failed chunk. The later dedicated assertions after the failed loop, including its later A12 observation, were not reached and receive no credit.

The bounded14 group actually reaches a,b,r PASS and s FAIL. Its later ten labels u,v,w,ze,zg,zl,zr,zu,zv,zw are unexecuted in that child, as are its later checks after the s assertion. Do not call all14covered, successful reexport or a current full two-judge campaign. Remaining admitted rows, exact whitespace expectations, registered outside repair and final14space/both-reader/Native reexport obligations remain due.

## Identity and audit limits

Worker branch work/f-x344-codex has exactly the three declared dirty paths: html.rs, regression_test.rs and HLD10. Independently authenticated every5036entry in FIXED1-TRACKED.json,0mismatches. Current fixed importer SHA256 `801cba3d97a53d2aeb6bf0f51ecc1827a7a81a4dcfb50511ace20df4b70a52d4`, unchanged writer `b6398b97e135f5b1b079a7a987696bfe0ec0386f7d3ca98c245e229f37ed7429`, test `5cd44fe0378753bbfb0e42f32e263a783e02837d4ba062e8033ec9540b8b5ca1`, HLD10 `8e707fc992ea9a5966583d0eabbcb501ce275f5249925898128f4ca3a7358fe0`.

The executed fixed1 regression artifact is SHA256 `0f4560e1e3f60edc9b294979d9d5c3e0d13bfc82f56e59281fb2a3379d5652ac`. Its preserved bytes independently reauthenticate. Both identified children returned101 with no timeout according to FIXED1-RESULTS.json. The bounded log SHA256 is `704306b66ac6ba669e16b6be54c770223066962e0e22fff7de30669b1b2b9f2d`, all335 log `0114c87ca08fe7eacd157780dd64e112f8e28ee34857b787aa700f20ed2aeabb`, selection inventory `9495934066331fc94a4bf89890d9b21582bf0b5f88b2218fc7ab5c8bf8cfec87`, and5036manifest `c8890a765946acd5114e59a89a4965dbdf1db55f3eb377520ceea6470bdba2da`. The artifact is opt1 with debug assertions/overflow checks. No performance claim follows.

No Source/probe edit, Cargo, new executable replay, target mutation, progress/seal/canonical/status/commit write or repair occurred. No new runtime source-gap property dump was produced: physical source construction, actual package-open success, the current direct-mark path, literal emitted markup and recorded import provide the attribution. No independent current oracle was run here. No full F344 microscope, clean implementation verdict, LOCAL completion or backend permission is supplied. Review ends with this report and all ownership returns to INT.
