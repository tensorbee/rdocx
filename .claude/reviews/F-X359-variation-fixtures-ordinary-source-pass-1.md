# F-X359 variation fixture source, ordinary pass 1

Independent changed-source review of field_text_review's frozen 26-member fixture packet. Verdict: 1 defect, 0 smells, 0 nitpicks. The packet is not yet ready for the proposed standard compile/discovery/four-body selection until D1 is corrected and independently reviewed. No body, fixture premise or variation kill is claimed executed by this review.

Root supplied fresh report preflight355541. I did not author these test additions. Only this review report is written, with no source/proposal/plan edit, compiler/test/candidate execution, old helper/controller, process probe, Git or remote action.

## Defects

### D1, external hyperlink preservation checks observe labels but not targets

The new M3 test checks external references only with saved.contains("external name") at `.claude/scratch/F-X359-ordinary-variation-fixtures-20261120/PREPARED/crates/rdocx/src/field.rs:26669`. M9 makes the same check at `PREPARED/crates/rdocx/tests/regression_test.rs:426521` under that packet. Neither assertion reads the actual external hyperlink anchor or verifies the label-to-anchor association.

The retained reviewed contract explicitly requires both external references intact at `CONTRACT/ORDINARY-REGRESSION-VARIATIONS-PROPOSAL.md:21` and every original external field/reference preserved at `:60`. An output that rewrites the external CurrentChoice anchor to FirstPhysical while retaining its text and both original bookmark pairs passes these label checks. The generated entry still correctly references FirstPhysical. Both standalone PAGEREFs retain their names and both bookmarks still resolve to Omega on the same page, so the stronger generated-signature, marker, bookmark and layout assertions do not independently reject that reference retargeting. Full repeat equality only compares the already changed first output with its repeat.

Require an assertion on the actual preserved external hyperlink targets, associated with their own external text/owner and outside the generated TOC span, in both new tests. Do not count the generated FirstPhysical link or standalone CurrentChoice PAGEREF as proof of those external anchors. This is a missing required test assertion, not an observed product retargeting or executed mutant. Preserve all existing desired selection/signature/premise assertions and original test bytes.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Packet, source and original assertion preservation

Direct hashing and byte-length checks authenticate all 26 manifest members. Manifest SHA-256 is `7ceff4b28faf93bf492fdd042caf163d13263a248830c713b4eec407a957dbb8`. Current private Field and regression files equal their complete prepared snapshots, SHA-256 `1ee0927516d44bcd816cd8250f4d79a1f1da7c895599def1485d730265ecdbc0` and `1892c5e8b0d7a55d3ae283242c06ce59211dd3fea0d44541df568c9fb503bb3d`.

I removed each exact retained addition in memory from its prepared full file. Each occurs once, and removal restores the complete beforeimage, Field09c4076f and regression6bccb618. All original production and test/helper bytes, including the original broad-map correction and expected vectors, are therefore preserved. The before/prepared inventories each contain5567inputs, differ only in these two files, and all prepared hashes match the current private tree. No production variation is installed.

Both new M3/M9 literal constants equal the retained XML fixture byte-for-byte, SHA-256 `fb121919b686c26058e52d7d5b2f5a235e7e347492f7226f7f8b229a96716d98`. Identical fixture input does not turn two distinct body outcomes into one executed result. The selector inventory describes three LIB bodies and one normal body, still uncompiled.

## Other source checks with no finding

M3's current-link premise uses actual captured source and the real projected candidate at `PREPARED/crates/rdocx/src/field.rs:26618`. It asserts a typed TOC1 current hyperlink, actual CurrentChoice anchor inside the captured result span, qualified original markers and physical extent/order, same captured operation/model identity, accepted/physical run coordinates, named-range boundaries and rejection by the whole-paragraph predicate before the Some91 assertion at `:26659`. The public result checks generated FirstPhysical link/PAGEREF, original marker/bookmark values and live repeat without an extra save. Those are substantive planned discriminators, subject to actual premise qualification and D1's external target gap.

The shared owner observer at Field `:26595` compares the actual operation's collected paragraph pointer/path/accepted run coordinates with the real scan and verifies the fragment's index/model pointer. It does not fabricate an admitted owner or weaken an existing selection check. The marker observer at `:26557` resolves actual Word QNames and attributes. Helper definitions are in the existing module and reused unchanged, as exact addition removal proves. No production eligibility algorithm is reimplemented as an expected-result helper.

M6's empty-envelope body at Field `:26679` has no-extra, foreign-before and foreign-after rows. Before each desired selection it checks exact capture, qualified Word markers, actual pair bounds/current owner and accepted-run coordinates. Foreign rows observe an actual Empty urn:opaque hyperlink event, exact byte range outside the pair and actual retained current raw content. The empty owner introduces no accepted child run/control, so the proposed variant cannot be credited from a deliberately missing content-owner premise. The actual future selector outcome remains unperformed.

M6's property body at Field `:26736` has Word, foreign, locally rebound and aliased Word rows. The existing expanded-QName observer checks real captured child/parent positions. Actual typed SDT properties, one content run, current Heading text and exact marker/named-range offsets precede the Some7/None expectation. Both positive namespace controls and negative raw property contexts remain. No assertion from the earlier property corpus is changed.

M9's helper at `PREPARED/crates/rdocx/tests/regression_test.rs:426459` uses actual deterministic layout, bookmark page/section facts, positioned TargetPage records and real page-reference names, not a synthetic evaluation context or page table. It checks both actual destinations resolve to the same first page and requires both independent name/value rows before and after rebuild. The standalone operand observer at `:426437` parses actual outside-TOC unstyled paragraphs and checks their real Field operands/caches. Exact generated link/PAGEREF signature remains required at `:426525`, stronger than equal page text.

The prepared normal body saves the first result once through to_bytes at regression `:426513`, observes that package's XML with the existing saved-XML helper, and fresh-reopens those same bytes only after the live output assertion at `:426527`. The repeat then uses the ordinary document_xml save helper and compares complete XML. The earlier uninstalled extra-save draft and later owned BookmarkRef text correction remain preserved as static drafting feedback, not compiler failures, semantic REDs or kills. No hidden extra save was introduced into the M3 live repeat.

## Readiness and handback

D1 is a narrow test-source correction. After it is independently reviewed, a separately granted standard pinned no-run build, exact discovery and only these four unchanged-production desired bodies is the appropriate next evidence. A compiler/lifetime/API error is setup feedback. An actual capture/current-owner/QName/layout/placeholder premise failure must be retained and classified before any variation or assertion change. No existing pass, prototype aggregate or source equality supplies these missing executions.

No M3/M6/M9 variation, kill/restoration, source-role/performance, B1-B3/P1-P10/A1-A14, provider or full F359 acceptance is earned here. All original frozen evidence remains at its own producer. Review ends with this report and returns to Root for a separate remediation phase.
