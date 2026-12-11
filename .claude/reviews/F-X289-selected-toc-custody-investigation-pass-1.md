# F-X289 four selected TOC custody joins, investigation 1

Conclusion: no exact whole-member or ZIP-container-only bridge closes these four joins. Each actual selected package differs substantively from the corresponding retained public-route native input. The selected45-source contract and its criteria remain unchanged. No package is substituted, normalized, rerendered or reclassified as qualified.

This bounded read compared the four actual selected DOCX files, the four matching no-u public/native-input files, their retained generation/queue/action records and prior library outcomes. Only read/hash/stdlib ZIP and XML analysis ran. No product parser/import, factory, native action, extraction, render, build or benchmark ran. No registry, plan, source or tracker was created or edited.

## Exact paired identities

Selected files are under N/layout-schema-order-v3/inputs. Corresponding native-input files are under N/layout-toc-public-route-1/inputs and named in N/NATIVE_TOC_EIGHT_ACTIONS.json. N denotes `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh`.

| Selected source | Selected SHA256 | Actual native-input source | Native-input SHA256 |
|---|---|---|---|
| `273-toc-merge0-styled0` | `ec775d442030db385f2b028b22781a45b5feeaa9f92964da26b16f56f86421d6` | `toc-o-h-merge0-styled0` | `b9152f3c98f61c56037ffceaa46a71d5c648650ae6214a7adb43a9c2e1a5eb68` |
| `273-toc-merge1-styled0` | `85c1e1a046d66f176d9b0e4895fdfbbd76aa0808b520c4218eb58c7358056887` | `toc-o-h-merge1-styled0` | `6f43f940ce35914b82bb848ad3695afdaf7dbc583773a41a9575a4d1fd94b08b` |
| `273-toc-merge0-styled1` | `1e8a6891de3796c2e82651b1b0de4d5fee1f06b9da013b7526dfd71b3eed4f1a` | `toc-o-h-merge0-styled1` | `d3bcd3de51f57ead1da89418a296d79ae5f918bf27e79f309b442ef21fd80f1f` |
| `273-toc-merge1-styled1` | `c4144afc2f2e5fdc73125c6e882b30ffda10635b8e86be4b56523464524273fe` | `toc-o-h-merge1-styled1` | `6a3f022a6e1811215051bfe69afb8b4c454778584090a7df4be6a846eae061f8` |

All eight current files match their selected/authentication or actual action-record hashes. This associates each native observation with its actual public-route source, not the selected reconstruction. Native saved/reopened DOCX files are later distinct outputs of those public inputs and cannot retroactively change the selected source identity.

## Whole-member result

Every pair has the same10 member names, but different ZIP member order. Six complete member byte strings are equal in each pair:

- `_rels/.rels`
- `docProps/app.xml`
- `docProps/core.xml`
- `word/fontTable.xml`
- `word/settings.xml`
- `word/theme/theme1.xml`

Four complete members differ in every pair. The following three differences are shared by all four pairs:

| Member | Selected bytes / SHA256 | Native-input bytes / SHA256 | Expanded/source result |
|---|---|---|---|
| `[Content_Types].xml` | 1194 / `c3e35b27a658d0a8cc36ee5e7b704060fb8a5cc420551c8eb884da73171d1532` | 1202 / `5c7ad9d21e08fa25376ee2e4420fdcf6db9593c149fc8c70f40d4eadda642538` | Same ordered expanded children and attributes. Declaration/lexical serialization differs. |
| `word/_rels/document.xml.rels` | 704 / `671c3cfaf4c3605e6e81433ce3b4d50c8b37d23f140531fec6c35c453862559c` | 717 / `90a5dcf86d85bef6e4bbb983c52a32daf7a31497647729a112a35288180c17f0` | Same ordered expanded children and attributes. Declaration/lexical serialization differs. |
| `word/styles.xml` | 7257 / `0c456dc24f5a67807e67f3fe194688d0c26883e339d8dcd87a6391993dc34d3f` | 6490 / `c5faded18100f49ac0a807d6216e9c716810a6c38e95d9538a077459510de9c2` | Unequal complete style tree. Selected adds five style definitions, common17 styles and docDefaults match. |

The substantive main-document differences have distinct hashes:

| Pair merge/styled | Selected document.xml bytes / SHA256 | Native-input document.xml bytes / SHA256 |
|---|---|---|
| `273-toc-merge0-styled0` | 5388 / `33c73776e78b5a79ee77c7d7ae65c06cf91a916b79f3ea059cbbdb081022a40d` | 2179 / `5a9ad67e1a6aa2353766ec7d7c2eb1172edc4d257accbfac6520f298893cc269` |
| `273-toc-merge1-styled0` | 5426 / `9df89a17ef2f220a4f34d1b166e9bd1af0c956cd5e81c376c60165b94f726e12` | 2251 / `0244b98119c493ddbdf2bcdc4a3bb804fb6a5f83e493ccd1d3865776b0241794` |
| `273-toc-merge0-styled1` | 5488 / `e8dfea6ffe97ef093e3c6b61f4913475188630baef31d64446a116b88d0e2a49` | 2222 / `ba2a59fccd59d7b18492bb117025a387dfbec45b77bf501b35fc4e056dd5d8af` |
| `273-toc-merge1-styled1` | 5526 / `5e02c36e98b3e11b551a14c4e661253f35070521b59741856995d63b4c77594e` | 2294 / `5d05ad094fa9c7a6e8e664622913198ad9b0a9b56eb41d47c3069b416017bac4` |

Thus container timestamps, compression or member order cannot explain the hash difference. Even though package-control expanded trees agree, document.xml and styles.xml do not. Expanded checks are read-only observations, not a normalization rule or permission to replace original bytes.

## Concrete source differences

The raw reconstruction factory at `N/layout-opc-root-v2/generate_layout_fixtures.py:207` builds two table rows and four cells. At `:211`, it emits a simple field with instruction `TOC \o "1-3" \h \z`, cache STORED, no generated target bookmarks, and direct exact spacing. The simple-field constructor is at `:60`. The public factory at `N/layout-toc-public-route-1/generate_public_toc.py:38` creates a Document, two body headings plus Body text., three table rows/six cells, and insert_toc. At `:51` through `:65`, it uses a complex begin/separate/end field and changes one actual instrText to `TOC \o "1-2" \h`. Those are actual different field representations, instructions, caches and physical owner graphs.

All four actual selected document members contain one fldSimple, zero instrText and zero fldChar elements. All four actual public/native-input members contain zero fldSimple, one instrText and begin/separate/end. The selected cache is STORED. The public inputs already contain the generated TOC title/cache paragraphs and real `_Toc` bookmark targets. The actual bookmark counts in the four public inputs are:

- `toc-o-h-merge0-styled0`: 2 bookmark starts. Selected counterpart: 0.
- `toc-o-h-merge1-styled0`: 2 bookmark starts. Selected counterpart: 0.
- `toc-o-h-merge0-styled1`: 2 bookmark starts. Selected counterpart: 0.
- `toc-o-h-merge1-styled1`: 2 bookmark starts. Selected counterpart: 0.

Both constructions retain the same declared restart/continuation combination for their merged cases and the same styled physical cell10 choice. That common intended selector distinction does not make the physical source equal: the public input has an additional third row and neighbor cells20/21, generated target bookmarks and extra TOC/body paragraphs. No lexical vMerge or common title alone proves omission or target equivalence. That remains actual source/placement authority.

Selected section context is explicit Letter, nextPage, top/bottom720twips, left/right1440, header/footer360. Public/native-input context is Letter with top/bottom1440, left/right1440 and header/footer720, and no matching explicit nextPage type. These change authored paragraph/furniture geometry rather than merely ZIP representation. The raw factory's section defaults are visible at `N/layout-opc-root-v2/generate_layout_fixtures.py:64`.

Selected paragraphs have direct spacing before0/after0/line240/exact and selected text runs have direct Liberation Sans/size22half-points. The exact construction is at that factory `:28`, `:29`, `:48` and `:56`. Corresponding public body headings have pStyle Heading1, generated bookmark endpoints and no equivalent direct run font/size or spacing override. Common docDefaults are expanded-equal, including Liberation Sans22 and paragraph after160/line259/auto, but different direct versus inherited properties still matter. This is an authored-property fact, not actual used-face/size or layout qualification.

The selected styles part has22 style definitions and the public styles part17. The five selected-only definitions are BaseInd, FirstLine, Derived, HangOver and DerivedH. All common style definitions and docDefaults compare expanded-equal in the inspected pair set, and the style-part hashes are constant within each construction cohort. The unused style additions alone need not explain any rendered result, but whole-member equality is false. No unsupported causal attribution is made.

Both document roots have no non-namespace attributes in the inspected XML. Actual namespace declaration contexts differ: the selected factory declares w/r/wp/a/wps and repeats local w declarations in generated property fragments, while the public source declares w/r/mc/wp. The same Word expanded names in the common modeled elements do not erase these lexical/source-context differences. All actual bytes remain retained. No generic alias/QName, foreign-content or dynamic-field/default equivalence is assumed from an ElementTree view.

## Existing provenance and old outcomes

`N/layout-schema-order-v3/PROVENANCE.md:5` limits its successor edits to a floating table and six rotated sources. At `:13`, it states the other48 packages remain byte-identical. These four TOC inputs therefore retain the raw reconstruction source, not a later complex-field repair.

`N/layout-toc-public-route-1/REPORT.md:5` expressly preserves the four old fldSimple results as nonqualifying and describes the public cases as new distinct source hashes. Its `:9` and `:11` record the actual3x2 public construction and complex-field route. Its `:19` retains the real RC3 producer rather than relabelling an earlier artifact. The public queue and actual native action records bind those new sources, not the selected raw sources.

`N/layout-remaining-library-1/COVERAGE_AND_HOLDS.md:13` and actual LIBRARY_RESULTS.json retain each selected input's CLI rebuild exit0 with entry_count0, bookmark_count0, diagnostic_count1 and STORED PDF. All four actual retained rows carry their exact selected hashes. An exit0 is not successful required TOC rebuild/target semantics. The later public source's2/3 entries and native update/save/reopen do not turn those earlier rows into success. These observations also do not isolate one field/parser cause or establish a newly proved product defect, since multiple substantive input factors differ.

## Exact remaining evidence and boundary

No whole-member bridge is available between these four selected inputs and the matching inspected native public inputs. The retained records examined do not supply actual selected-input native update/save/reopen results or successful selected-input library TOC/target outcomes. They do supply exact selected bytes, their nonqualifying old library outcomes and distinct successful public-route/native observations. Keep those roles separate.

F289's selected-source identity and original operation/target/page/label criteria remain bound at `.claude/plans/F-X289-design.md:71`, `:95` and `:99`. The four current gaps must remain explicit in the eventual registry. No names, shared font defaults, common package controls, matching title lists, generic native8 evidence or A8-specific omission disposition closes them. A new automatic native campaign, fixture conversion, source substitution or acceptance reduction does not follow from this report. Root owns any later contract/evidence disposition. This is a bounded negative bridge result, not a claim that no other authentic record can ever exist.

## Read-source pins

- `.claude/scratch/S96.1-design-inputs/rendering/F289_SELECTED_INPUT_AUTHENTICATION.json`: `dc0c42632f899956b1d8c1ae54500629d6e4057e23e9690ccc9254e1a5115c6f`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/NATIVE_TOC_EIGHT_ACTIONS.json`: `e646480b371c5839d61ba2cae8c2b174f535d89ff8effbe723b30b42d9992c2f`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/layout-opc-root-v2/generate_layout_fixtures.py`: `49daf949d0900efdbc728a2fc5c04ef2ac7a3ea4e1873b502a0c39389c97aa46`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/layout-schema-order-v3/PROVENANCE.md`: `a97e958ab15c28ff8168511a80f70e188a5459a6df8c793c293267edc347c8d9`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/layout-schema-order-v3/GENERATED.json`: `6d54100fb0811e040bb9d5b143791daed49da282ca947569904205f4ae764f9a`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/layout-toc-public-route-1/generate_public_toc.py`: `70bdf0e4b1db004487e890f8bd1837059fb2f304543463885b77f14d302640ee`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/layout-toc-public-route-1/GENERATED.json`: `45cc2150c7189b7374a4fa56e51bbca4a8d50c96d1cae8c6c1bfc93cd43ee8bf`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/layout-toc-public-route-1/WORD_QUEUE_FULL.json`: `dc31c270e7fdfb1f6894353d0f5c6f2fc9c1e4f9d9eda019f9c35aba7665d2af`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/layout-toc-public-route-1/WORD_QUEUE_MINIMAL.json`: `ad14f43b5dabd192af7d6848a318a1a73489f63394cac925e3819bb2bb14c958`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/layout-toc-public-route-1/REPORT.md`: `71ee64bd77e338076e215b1d863cf87e99e78d05be026745c3b62586c3e2a9df`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/layout-remaining-library-1/LIBRARY_RESULTS.json`: `720695c88f0cf1b375fffb8d30fcc7cb4c19a108c9e673bcd2f01057f2ecf916`
- `.claude/scratch/S96-final-evidence/s96-release-freeze-20261108-1/native-refresh/layout-remaining-library-1/COVERAGE_AND_HOLDS.md`: `659ba78ade7d2f8d928463f9737fcaef1aa4e437d4eb36b240389eee4390deda`
