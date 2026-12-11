# F-X399 baseline-input applicability, pass 1

**Verdict:** 0 defects, 0 smells, 0 nitpicks. Static inventory identifies no F399 imported paragraph-section reference trigger in the seven existing baseline-matched sample XML sets. This is historical input evidence, not a current generator run, hash-gate pass or implementation approval.

## Actual roster and provenance

`scripts/hash_harness.py:33` selects seven generated samples, not 49 independent DOCX fixtures. Each sample has three XML-part entries, page1.png and pdf/pages, pdf/resources and pdf/bytes, totaling 49 at line 49. The exact seven-entry suffix set for each sample is therefore:

`word/document.xml`, `word/styles.xml`, `word/numbering.xml`, `page1.png`, `pdf/pages`, `pdf/resources`, `pdf/bytes`.

The immutable manifest is `scripts/hash_baseline.json`, SHA `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`, with exactly 49 entries. All seven canonical `samples/<name>.docx` files already exist. Read-only ZIP/XML inspection and ordinary SHA checks establish that all 21 selected XML digest/absence entries match that manifest. Invoice numbering is actually absent and matches its explicit null baseline entry (`scripts/hash_baseline.json:22`), not an unavailable input silently treated as empty.

The existing seven PNG and seven complete PDF byte digests also match their 14 manifest entries. Thus 35 raw-byte/absence entries were independently checked. The fourteen PDF pages/resources fingerprints were inventoried but not recomputed. No harness, PDF oracle or rendering operation was run. Matching complete PDF bytes is not represented here as an independently recomputed structural fingerprint.

## Physical XML inventory

Counts below come from qualified Word elements in each existing main-part XML, with reference attributes checked against the actual relationships namespace. Related Word XML parts were also parsed read-only to check for the same paragraph-section pattern. All inspected Word XML parts were available and parsed successfully. ZIP members are identified inside their actual `samples/<name>.docx` package rather than materialized as new files.

| Sample and seven baseline entries | Main PPr/sectPr | Header/footer refs inside those sections | Direct body-section header/footer refs | Word XML parts inspected |
|---|---:|---:|---:|---:|
| feature_showcase | 2 | 0 / 0 | 2 / 2 | 8 |
| proposal | 0 | 0 / 0 | 2 / 1 | 9 |
| quote | 0 | 0 / 0 | 1 / 1 | 8 |
| invoice | 0 | 0 / 0 | 0 / 1 | 6 |
| report | 0 | 0 / 0 | 2 / 1 | 9 |
| letter | 0 | 0 / 0 | 1 / 1 | 8 |
| contract | 0 | 0 / 0 | 1 / 1 | 8 |

All seventeen direct body-section references carry qualified relationship IDs. They are the unchanged direct-body consumer controls, not the affected PPr-to-SectPr operand. The two showcase paragraph sections contain no header/footer reference descendants at all. None of the seven styles.xml or present numbering.xml parts contains a PPr section reference. The additional related Word XML inspected also contains no such qualified reference below a PPr section, including nested descendants.

Only the three selected XML parts have direct manifest hashes. The extra related XML inspection is bound to the actual present package, not claimed to be independently baseline-pinned by an unhashed member. No author or personal metadata was printed.

## Current generator source classification

The harness deletes and regenerates sample outputs before collecting hashes (`scripts/hash_harness.py:314`, line 334). Existing matching packages show what the recorded XML baselines represent. They do not prove that a future invocation on current or integrated source recreates those bytes.

The actual input program is `crates/rdocx/examples/generate_all_samples.rs`. Its registry names these seven builders at line 40. It creates and saves actual Documents, then requests deterministic PNG and PDF output at lines 61 through 80. There is no separate package-fixture loader in this generator.

Feature showcase starts from the Minimal profile at generator line 100. It authors headers and footers through existing methods at lines 123 through 126, authors two paragraph section breaks at lines 580 and 610, and appends a newly authored Document at line 667. The paragraph API installs a default-letter typed section and changes its type (`crates/rdocx/src/paragraph.rs:1818`, line 2563). It does not import a relationship namespace declaration. The simple append route clones actual body content and remaps numbering rather than loading a DOCX fixture (`crates/rdocx/src/document.rs:53842`, line 53966). These are authored inputs, not an imported Native8-style PPr namespace-loss witness.

The other six builders start fresh Documents at generator lines 717, 987, 1233, 1431, 1682 and 1839. Their header/footer methods and raw header-banner helper produce actual header stories. The raw helper begins w:hdr at line 2327 and explicitly declares Word and relationship namespaces at line 2334. It does not supply a main/style PPr section fixture. There is no generator reference to the F399 lower/native regression inputs and no imported DOCX/template read in these seven builders.

The source scan and actual baseline-matched XML agree: no existing baseline entry is positively identified as containing the F399 trigger. Feature showcase remains the only authored paragraph-section candidate and must stay in the integrated comparison. This inventory does not exempt its seven outputs, or any other entry, from the final gate.

## Decision boundary and remaining obligation

F399 has no formal feature dependency, but its approved plan retains the overlapping F357 source-lease barrier (`.claude/plans/F-X399-design.md:53`). This report does not claim or implement it. The governing plan read epoch is `6a6ad37118e6a7c1973e7dce38725c0a9342725018009e77c1c13c0d7b0c39ac`.

The inspected harness source is `0d968b4bc9bbe931df6ba3a7a2192d048b5731b8584254206d67a96cf179adac`, generator `4834205c6265b4ed57df698a3d4d2f53b8e7741eff8a6a64518f8a5f36cc15a6`. Reconcile these identities and actual integrated reader/generator provenance before the future behavior commit. No current regenerated output, exact future affected-entry set or zero-delta theorem is supplied. F357 and other integrated behaviors can separately alter samples. Any actual future delta still requires precise source attribution and reviewed expected behavior, preserving all 49 baselines.

Only this report was written. No baseline/output modification, generation, harness, product, Cargo, target, oracle, held-worktree or stopped-work operation occurred.

END. Review-only lease released.
