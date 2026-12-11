# F-X391 native Word design facts pass 1

## Verdict

Defects: 1. Smells: 0. Nitpicks: 0.

Q-S961-INT-223 is a documentary text-extraction defect in two summary records. It does not invalidate the authenticated packages or their independently checked structural observations. Adopt the finite native facts below with that correction, while retaining all broader design, implementation and final qualification debt.

This reviewer did not operate Word. Root records actual native cua UI actions in Word 16.115, build 16.115.26110837. The packet contains the recorded session and package evidence, not an independent screen attestation by this reviewer. The audit performed read-only byte/hash/ZIP and standard-library XML inspection. It did not execute product code, compare rdocx output, open another document, rerun UI actions, launch a process probe or modify the frozen packet. Raw author and personal metadata were not printed or copied into this report.

## Custody and provenance

Read `/private/tmp/s961-f391-word-design-facts-20261117-1/HANDOVER.md` first. Its SHA-256 is `a11b8a9f7b4bca9fb3403fc11e59be794a6a60911f8de5599076a48a91c3084e`. Manifest SHA-256 is `d0b186e0dbd8a7be16b8be289328231cc8e630049be5b416c901240f62b6e925`. All 41 regular payload files, totaling 281,075 bytes, match their declared exact hashes and sizes. Physical file membership is exact, plus the self-excluded manifest. References: `/private/tmp/s961-f391-word-design-facts-20261117-1/HANDOVER.md:1`, `/private/tmp/s961-f391-word-design-facts-20261117-1/MANIFEST.json:1`.

The session SHA-256 is `a14054ea01675ef5c7d632a88f5839cfa54af2f15a49d09e55604d6aee18654d`. It records creation and saving of the two-paragraph baseline, Save As to an independent pending copy, enabling Track Changes, inserting one footnote and its literal fixture text, and saving locally. Separate Reject and Accept Save As inputs were retained before the explicit respective All Changes actions. Track Changes remained enabled. The final acceptance inspection follows a repeated Save and the recorded Saved to my Mac observation. These are Root's recorded performed actions, not inferred actions from a package hash alone. Reference: `/private/tmp/s961-f391-word-design-facts-20261117-1/SESSION.json:1`.

The exact retained packages are:

| Role | File | SHA-256 |
| --- | --- | --- |
| Baseline | native-baseline.docx | 2bfe38bfb6e89c753fbcd280c844b6f5e669ccbf5d4293eeb7bbad8335ea779a |
| Pending original | native-tracked-note-pending.docx | 78679be353de4a417f7cd14a81e1a99fcba4546ffc15522388a3dc23057d85b6 |
| Reject exact input | native-tracked-note-reject-input.docx | 282e08ea85865b37745bf2cdf7d02f44de396fc225c71bea8720578abc1186dc |
| Reject final output | native-tracked-note-reject.docx | d4734df945a88a32e90135e76d743e04f9a36b02fcc680ec82bf977d378e1fab |
| Accept exact input | native-tracked-note-accept-input.docx | da1a38772fb1033a154aa41eef410d075cf934ea47c19ae8c5e5beaf074bbc3a |
| Accept final output | native-tracked-note-accept.docx | 15921f5fb8ab5dc19ab7c34811866069fc774fa458f02223c45baf9f75b98ba0 |

All six ZIPs have unique exact part membership corresponding to the observation records. Every retained part size and SHA-256 matches the package member bytes. The separately extracted baseline and pending parts also match their actual ZIP members exactly. Baseline and pending originals still have the exact hashes in SESSION, whose baseline/pending rows match the separate original observation record. The Save As inputs have their own exact hashes and must not be described as byte-identical copies of the pending package. Their relevant pending structure was independently inspected. References: `/private/tmp/s961-f391-word-design-facts-20261117-1/SESSION.json:1`, `/private/tmp/s961-f391-word-design-facts-20261117-1/BASELINE-PENDING-OBSERVATIONS.json:1`, `/private/tmp/s961-f391-word-design-facts-20261117-1/NATIVE-ACCEPT-REJECT-OBSERVATIONS.json:1`.

## D1, Q-S961-INT-223, pending summary duplicates the leading text space

The pending normal-note text is recorded with two leading spaces in `BASELINE-PENDING-OBSERVATIONS.json:140`. The same value is copied into `SESSION.json:210`. The actual retained pending footnote contains two w:t text nodes: one literal space and the fixture text. Their concatenation has exactly one leading space. The complete note's XML itertext also has exactly one. The later exact Accept/Reject input and final Accept records correctly show one leading space.

Evidence:

- `/private/tmp/s961-f391-word-design-facts-20261117-1/BASELINE-PENDING-OBSERVATIONS.json:140` records the two-space value.
- `/private/tmp/s961-f391-word-design-facts-20261117-1/SESSION.json:210` repeats it.
- `/private/tmp/s961-f391-word-design-facts-20261117-1/native-tracked-note-pending-parts/word/footnotes.xml:2` contains the actual one-space w:t followed by the fixture-text w:t inside normal footnote id 1. The extracted bytes exactly match the pending ZIP member, SHA-256 `7b9acdc648edbf7d0d89d1403c6c2c4f353111c06e39e1fc0dda516c9f6b6252`.

The defect is the documentary extraction, not a finding that Word changed text between these actions. No UI rerun or binary mutation is needed to establish the exact existing bytes.

Recommendation adopted by Root: preserve this frozen packet and its manifest unchanged. Add a source-derived erratum or successor documentary record specifying the exact one-space extraction, its source part and the two affected summary locations. Keep the original erroneous values as historical evidence. Do not re-save packages or silently rewrite SESSION. The current raw packages support the structural findings below despite this bounded summary defect.

## Independently established pending structure

The baseline has no body footnote reference, no normal footnote and no body insertion wrapper. Its Track Changes setting is absent. Its body retains the two recorded fixture paragraphs. References: `/private/tmp/s961-f391-word-design-facts-20261117-1/native-baseline-parts/word/document.xml:2`, `/private/tmp/s961-f391-word-design-facts-20261117-1/native-baseline-parts/word/settings.xml:2`.

The pending package has exactly one body footnoteReference to id 1, inside one body w:ins with revision id 0. Its footnotes part has separator id -1, continuation separator id 0 and one normal footnote id 1. The normal footnote's paragraph has pPr containing pStyle FootnoteText, followed by one w:ins with revision id 1. That wrapper contains a run styled FootnoteReference with w:footnoteRef, a space text run and the fixture-text run. There is no tracked paragraph mark under pPr/rPr, no normal-note deletion and no second normal footnote. Equality of the two insertion authors was checked privately without exposing either value. References: `/private/tmp/s961-f391-word-design-facts-20261117-1/native-tracked-note-pending-parts/word/document.xml:2`, `/private/tmp/s961-f391-word-design-facts-20261117-1/native-tracked-note-pending-parts/word/footnotes.xml:2`.

The exact Accept and Reject inputs each have the same substantive pending structure: one inserted body reference, normal note id 1, one note paragraph, one inserted note-content wrapper and inserted footnoteRef, with no tracked paragraph mark. They are observed Save As inputs, with their own package and note-part identities. The baseline body text is preserved in both. References: `/private/tmp/s961-f391-word-design-facts-20261117-1/NATIVE-ACCEPT-REJECT-OBSERVATIONS.json:1` and its exact input packages and part rows.

This is an actual native-produced counterexample to a premise that every newly inserted tracked footnote necessarily carries a tracked paragraph mark. It is one observed ordinary insertion shape. It does not establish a general safe grammar for every note, owner, author selection, nested revision or imported payload.

## Native Accept and Reject effects

The final Reject output has zero body references, zero body insertion wrappers and no normal footnote. It retains the footnotes part and both special footnotes, as well as the footnote and endnote relationships. Therefore the accurate observation is removal of the reference and normal note, not removal of the entire footnotes part or its relationship. Its two baseline paragraph texts remain. Track Changes remains enabled. References: `/private/tmp/s961-f391-word-design-facts-20261117-1/NATIVE-ACCEPT-REJECT-OBSERVATIONS.json:1`, exact package `native-tracked-note-reject.docx`, members `word/document.xml`, `word/footnotes.xml`, `word/settings.xml` and `word/_rels/document.xml.rels`.

The final Accept output retains one body reference and normal footnote id 1, with one paragraph, its FootnoteText style, FootnoteReference run, w:footnoteRef and exact one-space-prefixed fixture text. Both body and note insertion wrappers are gone. The normal note still has no tracked paragraph mark or deletion. The two special notes and note relationships remain. Track Changes remains enabled and baseline body text remains. References: `/private/tmp/s961-f391-word-design-facts-20261117-1/NATIVE-ACCEPT-REJECT-OBSERVATIONS.json:1`, exact package `native-tracked-note-accept.docx`, members `word/document.xml`, `word/footnotes.xml`, `word/settings.xml` and `word/_rels/document.xml.rels`.

The retained early acceptance inspection describes the unchanged acceptance input hash, `da1a3877...`, before the final Save was flushed. It is not the final accepted package, whose hash is `15921f5f...`. The final record correctly differs, and SESSION explicitly records the later Save observation. Preserve the early record as documentary timing history, not an alternative successful final output or a product regression. References: `/private/tmp/s961-f391-word-design-facts-20261117-1/EARLY-ACCEPT-SAVE-NOT-YET-FLUSHED.json:1`, `/private/tmp/s961-f391-word-design-facts-20261117-1/SESSION.json:1`, `/private/tmp/s961-f391-word-design-facts-20261117-1/NATIVE-ACCEPT-REJECT-OBSERVATIONS.json:1`.

## Adoption bounds

The packages and recorded UI session support these finite native facts and the correction in Q223. They do not prove the proposed F391 resolver's safe acceptance grammar, current rdocx behavior, library comparison equivalence, per-author resolution, other note kinds, moves, multiple references, reused notes, opaque/nested payloads, error atomicity, resource budgets or final Word qualification. An All Changes UI action cannot stand in for a selective author or revision API observation.

The record is design-fact evidence for one native Word case. The final sprint's actual Word session over the integrated product, other acceptance criteria and all existing riders remain pending. No binary fixture, raw personal metadata or user author value belongs in tracked artifacts. Only this sanitized review was written under the exclusive report lease. End this pass and return control to INT for the distinct documentary remediation and design-adoption phases.
