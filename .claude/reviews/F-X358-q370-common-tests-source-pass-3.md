# F358 Q370 common tests, source pass 3

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: clean mechanical Q388 ownership correction, suitable for separately selected compilation and qualification. Revision3 remains uninstalled, uncompiled and unexecuted in this packet. No semantic RED, observer qualification, Q370/B1-B4 closure or feature approval follows. This reviewer authored neither the correction nor these tests.

## Authentication and preservation

Independently authenticated all28 members and lengths against manifest SHA-256 `2c861ee363d7497a20f10446f28912bd1da96969d60386bd4e1e91a605a5991c`. Actual prepared text hashes to `7c504e9094511239ce455304bfe0d230ed4ff8fa7d28f658d3684b8fe6400019`. The preserved production beforeimage is text4da428ea. See `.claude/scratch/F-X358-q370-common-tests-revision3-20261120/MANIFEST.json:2` and `SOURCE-PINS.json:2` in that packet.

The complete revision2 16-member packet and original25-member packet also authenticate unchanged. Their manifests remain19a54a0c and ec15099d respectively. The failed compiler packet's9 members authenticate against8b146c97, and every copied member plus its manifest is byte-identical to the original. Evidence: `.claude/scratch/F-X358-q370-common-tests-revision3-20261120/PRIOR-PRESERVATION.json:2` and `FAILED-COMPILE/MANIFEST.json:1`.

Independently interpreted all four actual unified directions in memory. SOURCE.diff reconstructs the complete prepared text from the beforeimage, INVERSE.diff restores it, the focused forward reconstructs revision3 from revision2 and its inverse restores revision2. Removing the one20854-byte addition at the retained offset recovers every original source byte. Thus production, original tests and the old20 controls are preserved. Their selector roster and the three new selector names are byte-identical to revision2. The5567-entry before/prepared inventories have the same path roster and differ only at the proposed text.rs entry. These are sealed input identities, not a claim about a live tree. Evidence: `TEST-PROOF.json:2`, `PRESERVED20-SELECTORS.json:1`, `SELECTORS.json:1` and `REVISION2-TO-REVISION3.diff:3` in the revision3 packet.

## Ownership correction and retained assertion strength

The sole focused change is the else-if at `.claude/scratch/F-X358-q370-common-tests-revision3-20261120/prepared-text.rs:32440`. The local name cannot equal both fldChar and fldSimple. The existing fldChar branch consumes Option<String> line through expect, and the simple branch consumes it only on the alternate path. The compiler can now see the exclusivity directly. No String clone, new condition, weaker assertion, input change or observer output change is introduced. The later path update still uses word/local and does not reuse the moved line. Evidence: `prepared-text.rs:32391`, `:32422`, `:32440` and `:32444` in that packet.

Independently compared all three complete test slices with revision2, including their test attributes and separators. They match both predecessor bytes and the declared hashes a982c532,2f6d4827 and91ad85e9. The authored base, authored rt and imported complete-complex bodies remain at `prepared-text.rs:32610`, `:32638` and `:32666`. No semantic body or expected stage changes with Q388.

Q386's qualified cross-kind ordered stream remains substantive: target begin count is checked first, followed by the complete neighboring literal/Field event sequence. Q387's explicit qualified property children, actual decoded Word val, exact order/value vector and reached reopened model checks remain untouched. The eight qualification input proof records are byte-identical to revision2, retaining their distinct instruction/result/neighbor and property omission/value/order/namespace alterations. Evidence: `prepared-text.rs:32404`, `:32475`, `:32485`, `:32514` and `.claude/scratch/F-X358-q370-common-tests-revision3-20261120/OBSERVER-QUALIFICATION-PROOF.json:2`.

The observer's literal positive and eight expected caught failures still precede production targets. Failed qualification remains setup feedback. The authored bodies still require actual serialization and model/property preservation before the first missing-begin target. Imported recognition still follows positive serialized preservation of both lines. No later typed/reopened assertion is credited after an earlier failure. Evidence: `.claude/scratch/F-X358-q370-common-tests-revision3-20261120/COMMON-STAGES.md:5` through line15.

## Preserved compiler failure and readiness limits

The actual predecessor compiler41830, terminal191b7b, exited101. Raw JSON contains the E0382 use-of-moved-line error and its explanatory failure-note, followed by build-finished success=false. There is no selected test artifact or executed body. The error identifies the earlier fldChar expect and the independent later fldSimple consumption, exactly the source relationship corrected here. Evidence: `.claude/scratch/F-X358-q370-common-tests-revision3-20261120/FAILED-COMPILE/compile-result.json:2`, `FAILED-COMPILE/compile.jsonl:31` through line33 and `FAILED-COMPILE/compile.stderr:1`.

This was compiler feedback, not production semantic RED. No predecessor qualification or recognition result can be inferred. The correction is justified statically, but compiler success, exact discovery, observer receipts and actual body frontiers remain future separately authorized evidence. Existing20 evidence, scalar/lock/scoped/selected-simple cases, B1-B4, publication compatibility and final acceptance remain outside this narrow correction. No findings are manufactured from those acknowledged pending obligations. Only this fresh review report was written. Review ends here.
