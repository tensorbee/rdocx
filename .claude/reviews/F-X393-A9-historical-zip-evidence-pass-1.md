# F-X393 A9 historical ZIP evidence pass 1

Independent bounded historical archive, ordinary provenance and current declaration-owner assessment. No historical source, script, helper, executable or controller was executed. No expected value, baseline or product source was changed.

Verdict: 0 new defects beyond existing Q865, 0 structural smells, 0 nitpicks. Q865 now has a concrete redundant-declaration byte delta. The old expectation is supported by retained complete outputs and must not be labelled an unexplained stale value.

## Authenticated historical and current bytes

Authenticated all seven members of canonical `.claude/scratch/F-X393-Q865-historical-zip-intake-20261124`, manifest `26dcff5b2719515bf57affca728d84963fd486cc3d37730684788beeeb70831f`. Independently read each of the five exact custody output paths in PINS. All are byte-identical6289-byte ZIPs with full SHA256 `13b1e535179e6d93fc3f5824e03bb3abe5e6e8a991e8c6d92444bd2091173868`. They cover r3 Base/prototype and r4 Base1/Base2/prototype. The copied historical archive matches those originals exactly.

Current diagnostic output is6297 bytes with full SHA256 `9e78bd05688e5f4f30bba6f04fbb9754ee03f64d611068ff3503503d17faf58e`. Independently compared both actual archives: all11 entry names and their order agree, with no duplicates. Ten uncompressed payloads are byte-identical. Only word/document.xml differs,1577 versus1719 bytes. The exact old XML with the following71-byte insertion on each of its two existing hyperlink openings equals the entire current XML:

```xml
 xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
```

All other document bytes are exact. This is not an archive-only encoding mismatch or merely equal parsed summaries. The XML increases by142 bytes while the complete archive increases by8 bytes. Actual namespace-aware parent/use inspection confirms that both hyperlink parents already bind w to that same Word namespace, and both actual hyperlink names and anchor attributes retain their expanded names and HdrMark values. Header bytes, relationships, content types, properties and all remaining members are unchanged. No other payload difference is established.

## Retained ordinary provenance and its limits

Read the completed design custody's ordinary r3/r4 source-hash records, relevant log headers and Z1 rows, the per-part A9 comparison account and the literal fixture construction. `s961-f320-f329-design-1/logs/r3-fx329-a9-bytes.txt:5` records Z1's11/11 parts with no difference. The matching construction is in `probes/fx329_probe_r3.rs:561` through `:569`: genuine HdrMark header, range(false, simple(HdrMark)) and versioned public rendering. No probe was executed by this review.

The r3 Base log line38, r3 prototype log line39, r4 Base1 line40, Base2 line39 and prototype line235 record the same count2, Title mark, two resolved HdrMark references and one shared header facts. Their headers identify the test profile as unoptimized plus debuginfo and retain historical source/target path spellings. Those path spellings were read as log text only. The r3/r4 Base manifests agree on Native document1cea5d93, field85c4d0b7 and templatec0aacb25. Prototype records distinguish their own field/template revisions while retaining documentb2c30bfb. The canonical F329 plan records the preparation pins and prescribed Rust1.97.1/locked/offline/jobs2 configuration at line18.

These are actual retained output bytes plus consistent ordinary source/profile/log provenance. They are not a claim that the old complete dependency/build closure has been recreated or that each historical launch has modern structured invocation receipts. PINS explicitly records missing HANDOVER files in completed custody folders. Do not invent one or silently promote a preparation-era prototype to a current source run. The current same-input Base/current diagnostic and its all-seven restoration remain the separately audited evidence for F393 attribution.

## Current declaration owner and contract mapping

Current `crates/rdocx-oxml/src/text.rs:29996` through `:30036` is the concrete modeled hyperlink start writer. It obtains the real word-name plan and, when word.declaration is true, emits the Word declaration before its anchor attribute. `safe_hyperlink_name` at text30047 onward uses the actual source context in Source role, and at text30098 onward uses hyperlink-local attributes plus the actual emitted frame in Publication role. Missing applicable context can legitimately require a declaration for a standalone fragment. Publication with the actual matching parent can suppress it. The writer also retains producer extra attributes through its separate loop.

Two concrete callers are the paragraph hyperlink writer at text22553 and independent Source record writing at text29915. The latter carries its actual boundary role/context. Therefore the observed declaration is consistent with an existing generated start plan, but final XML alone does not prove whether the first addition happened during a Source snapshot, scoped/raw materialization, later Publication or retained replay. The declaration-planning lines are inherited from commits earlier than the F329 integration. A later F382 change retains its selected start plan for the end tag, and source blame alone does not establish that change as the historical cause.

F342's scope at `.claude/plans/F-X342-design.md:17`, `:18` and `:53` covers retained run roots and retained pPr children against their emitted scope. It does not by itself authorize stripping hyperlink roots. F355's contract at `.claude/plans/F-X355-design.md:28` protects producer attributes and Source-role bytes while reducing eligible generated closures under actual final lexical parents. Its A5 at line75 and owner matrix at line94 explicitly include hyperlink ownership. Its consumer map at lines36-47 focuses the concrete retained-run/pPr and actual owner/replay seams. This makes F355 the appropriate existing namespace-owner coordination point, with the exact hyperlink emission domain made explicit before implementation. It is not proof that an unfinished F355 API exists or that every matching declaration is eligible for removal.

## Recommended normal remediation and next evidence

Keep Q865's historical control FAILED and preserve expected13b1e535 and all49 harness entries. Route the now-concrete hyperlink generated-declaration case to F355's normal lifecycle, with a finite sole-plan consumer/acceptance amendment if its current retained-run/pPr implementation boundary does not already cover this actual start writer. If that would exceed the approved F355 boundary, register a separate normal S96.1 story for this hyperlink owner and retain its dependency/debt mapping. Do not add an opportunistic F393 XML stripping repair.

The next necessary proof is a narrow same-input ordinary public qualification that locates the first actual insertion and its writer role, actual parent frame, selected model/Source owner and whether the declaration is generated or producer-owned. Existing fixed bytes and these historical archives supply the before/after discriminator. No old epoch execution or larger investigation is authorized here. A static route proof may establish a stage where sufficient, but a guessed absent scope cannot establish generated provenance.

A repair must suppress only the proven redundant generated closure while preserving Source records, required standalone closure, genuinely local producer declarations, foreign/shadowed w bindings, effective expanded names and all other bytes. Qualify actual header sharing/section relationships, both REF outcomes, anchor values and complete unrelated-member equality. Obtain independent source review, actual RED/GREEN and meaningful restored controls under the normal compiler lease before resolving the debt. The existing full original assertion must receive its own actual outcome. Expected hash restoration may follow correct output, but no expectation update is authorized by this review.

The earlier F393-local differential result remains valid: its claim Base and repair both produce the same9e78 archive. These newly recovered13b outputs explain the concrete outstanding byte difference without attributing its introducing commit. End of assessment.
