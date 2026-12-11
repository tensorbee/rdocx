# F-X401 baseline applicability, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and conclusion

This is a static baseline-input assessment for the registered Q1300 repair at the ordinary body Start-section and PriorSectionProperties boundaries. It does not assess a broad document-to-body context rewrite. The complete ordinary caller map is independently recorded in `.claude/reviews/F-X399-composed-body-frontier-pass-1.md:27`. Its SHA is `186b5b32934602a9ec25b65d109101a602f1a938934d17541f2192a824335787`.

All seven historical main documents contain a direct body section and can exercise the ordinary body section boundary. None of those sections contains the demonstrated foreign-element or opaque namespace-dependent input. Their actual children and attributes fit the existing typed section branches, rather than a foreign or unsupported raw-child fallback. No prior-section revision payload occurs in the56 available Word XML parts inspected. These are current static input facts, not a future unchanged-output theorem, implementation approval or actual hash-gate pass.

## Roster and authenticated inputs

`scripts/hash_harness.py:33` selects feature_showcase, proposal, quote, invoice, report, letter and contract. Lines42 through49 map each to document.xml, styles.xml, numbering.xml, page1.png and three PDF observations, totaling49 entries. They are seven sample programs, not49 independent DOCX fixtures.

The existing F399 inventory remains available at `.claude/reviews/F-X399-baseline-applicability-pass-1.md:11`, SHA `34dfa88d4abfd4445e371ab144bcb63f135a08daee4e544dfeaa97a50d0ac17d`. This pass rechecks all21 selected XML digest or absence entries against the immutable49-entry manifest. All match, including the actual absent invoice numbering member. The earlier fourteen PNG/PDF byte checks and fourteen uncomputed PDF structural fingerprints at that report's line13 remain historical evidence. This pass does not repeat or relabel them.

ZIP members were parsed read-only in memory. Each main document is one physical XML line, so the input citations below identify actual package members at line1. Extra related Word members are available in the present package but do not acquire independent manifest coverage merely because their containing ZIP was inspected.

| Historical input, actual member line1 | Direct body sections | Header/footer refs | Word XML parts | sectPrChange anywhere in those parts |
|---|---:|---:|---:|---:|
| samples/feature_showcase.docx!word/document.xml:1 | 1 | 2 / 2 | 8 | 0 |
| samples/proposal.docx!word/document.xml:1 | 1 | 2 / 1 | 9 | 0 |
| samples/quote.docx!word/document.xml:1 | 1 | 1 / 1 | 8 | 0 |
| samples/invoice.docx!word/document.xml:1 | 1 | 0 / 1 | 6 | 0 |
| samples/report.docx!word/document.xml:1 | 1 | 2 / 1 | 9 | 0 |
| samples/letter.docx!word/document.xml:1 | 1 | 1 / 1 | 8 | 0 |
| samples/contract.docx!word/document.xml:1 | 1 | 1 / 1 | 8 | 0 |

The seventeen references have nonempty relationship-qualified IDs and Word-qualified type attributes. Direct sections have no root attributes, no namespace declarations anywhere in their subtree, and no foreign or unqualified element/attribute names. Their used namespace bindings are inherited canonical w=Word and r=relationships. There is no alternate Word alias, foreign-w child, shadowed reference, unknown opaque child or namespace-dependent root attribute within these seven direct section inputs.

## Actual fields against the current typed parser

The seven direct sections contain only empty headerReference, footerReference, pgSz, pgMar and optional titlePg children. The relevant parser is `crates/rdocx-oxml/src/document.rs:11326` for empty page size/margins, line11533 for headerReference, line11562 for footerReference and line11591 for titlePg. Every actual child is empty and has only the listed recognized attributes. This conclusion is from physical XML plus source inspection, not a product parser execution.

All seven pgSz children have Word w=12240 and h=15840, with no orientation or other attributes. `parse_page_size_attributes` at document11971 recognizes these two qualified names and parses their integer measurements. All pgMar values are decimal integers within the existing i32 measurement range. Their exact value tuple below is in top, right, bottom, left, header, footer, gutter order. `parse_page_margin_attributes` at document11996 recognizes every actual key and assigns the corresponding typed field. The modeled-attribute checks at document14224 and14252 likewise admit these names and values. No child content, unknown key, nonnumeric measurement or unsupported orientation selects a raw page-property fallback here.

| Sample | pgMar tuple | Typed reference order | titlePg |
|---|---|---|---|
| feature_showcase | 1440,1440,1440,1440,720,432,0 | H default/rId4, H first/rId5, F default/rId6, F first/rId7 | empty, true |
| proposal | 2292,1440,1440,1440,720,432,0 | H default/rId1, H first/rId2, F default/rId3 | empty, true |
| quote | 1080,1080,1080,1080,720,720,0 | H default/rId1, F default/rId2 | absent |
| invoice | 1080,1080,1080,1080,720,720,0 | F default/rId1 | absent |
| report | 1440,1440,1440,1440,720,720,0 | H default/rId4, H first/rId5, F default/rId6 | empty, true |
| letter | 2000,1800,1440,1800,720,432,0 | H default/rId1, F default/rId2 | absent |
| contract | 1800,1440,1440,1440,720,720,0 | H default/rId1, F default/rId2 | absent |

The reference branches inspect the qualified type and relationships id, then append each nonempty ID. Actual types are default and first, with no unsupported type values or duplicate same-kind types. Empty titlePg has no attributes and selects the existing true value at document11592. There are no pgNumType, cols, other raw section properties or nested revision children in these direct sections. Thus none is positively identified as a retained raw child whose inherited foreign binding would be newly closed by F401. This does not imply that arbitrary body sections or future generated output are unaffected.

## Reachable boundaries and distinction from F400

The harness invokes the ordinary generate_all_samples example at `scripts/hash_harness.py:319`. Its seven-builder registry is `crates/rdocx/examples/generate_all_samples.rs:40`. Each builder constructs a fresh Document, and all converge on export_all at line61, Document::save at line63, deterministic page PNG at line67 and deterministic PDF at line74. This is ordinary generation/save/rendering, not the standalone checked-section editing adapter.

The prior F400 inventory at `.claude/reviews/F-X400-baseline-applicability-pass-1.md:21`, SHA `79bd0e16e4cb847f958b95cec3ea8b1bc67f4f64c856a802db672cfee864ace2`, supplies the separate checked-adapter production call cut. Its lines25 through27 explicitly distinguish ordinary package/model import from that adapter. F401 changes an ordinary section boundary instead. Full-document parsing dispatches to CT_Body at `crates/rdocx-oxml/src/document.rs:15413`, and the first Start sectPr reaches the targeted typed section call at line15016 through15028. Existing saved inputs have exactly one such section each. Therefore all seven are relevant ordinary-route controls. F400's unreachable-adapter conclusion cannot be reused as a F401 exclusion.

PriorSectionProperties dispatch requires a nonempty actual Word sectPr under the SectionPropertyChange kind, at `crates/rdocx-oxml/src/revision.rs:286` through310. The current section constructor call is revision2326 through2337. The56 inspected Word XML members contain zero sectPrChange and hence zero nested prior-section payloads of that shape. This is an input absence conclusion. The generator creates fresh samples and has no section-change, comparison or checked section-replacement call identified in its ordinary source. A new generator path, a changed producer or a broader repair invalidates that applicability assumption. No separate revision runtime is claimed.

## Bound identities

| Source or record | SHA-256 |
|---|---|
| scripts/hash_baseline.json | a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb |
| scripts/hash_harness.py | 0d968b4bc9bbe931df6ba3a7a2192d048b5731b8584254206d67a96cf179adac |
| crates/rdocx/examples/generate_all_samples.rs | 4834205c6265b4ed57df698a3d4d2f53b8e7741eff8a6a64518f8a5f36cc15a6 |
| crates/rdocx-oxml/src/document.rs | c140020e41a9db3b3827f49fab125b11947ea8492f718c9fd496886fe60bbd72 |
| crates/rdocx-oxml/src/revision.rs | 2a9afc98b2305087c814ffefa759bd68438fc732d35ee31a927acfc75523fb47 |

These are this static read epoch, before any F401 product implementation. Historical package XML matching the manifest does not prove a current executable reproduces it. A prospective section-boundary fix may be expected to leave these fully typed canonical cases unchanged, but actual integrated source applicability and all49 deterministic observations remain mandatory. Any unexpected delta needs a reviewed explanation tied to the real behavior diff. Never re-record the baselines to absorb it.

Only this assigned report was written. No source/test edit, generator, harness, PDF fingerprint, Cargo, target, product execution, held-worktree access or excluded investigation occurred. Actual OLD/FIXED body and admitted prior-section regressions, Native lifecycle, scoped checks, meaningful sensitivity, HLD, independent microscope and final integrated qualification remain separate obligations.

END. Review lease released.
