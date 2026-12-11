# F-X401 full working microscope, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Entire reviewed scope

Independent full correctness, contract, panics, OOXML, tests and structure review of work/f-x401-codex against Base `0aaa4961f01d1048f46ec3ffa4c094d68cfae11e`. Read repository guidance, canonical microscope, approved sole plan/contract53438759, baseline78677229 and worker progress. The entire diff is exactly seven files,915 additions and5 removals. It contains two production boundary changes,858 added test lines in existing modules, and four planned HLD updates. No new file/module/API/helper, broader document-to-body policy change or F399 worker implementation is included.

Authenticated every current file and full snapshot in `.claude/scratch/F-X401-evidence/FREEZE-seven-files.json`. Full diff SHA is `a73e1a97c03dc4463497b41950dc98940c2421817ed8ea4885e50137ba9be061`. Lower document is `05b310c80bf75078136dcf463375ef958cba03d878821a8ab7e44a5470e4440c`, revision `17d0f08ca3f78a9acd36ea323c24b589f4e61df9353f655e0ed3008f6b87b543`, Native document `eeded92c512b3d46e8a83be80053fe09b310d21eb3693b4d351ed5c696dafa3c`. HLD04/10/12/14 hashes are respectively `896c4bf3a9421a203d06a503700438ce99281a55c1b21797ba0331070963008b`, `c1573431dcc68c71c04ebcec2adf039272dd6755bcdb3dcd3a97f6a6e128cc46`, `4e819f10a49bcce160637ad5d4c2dcfff6afbf719280006249d3e8a2dcd67cfb`, `69e70a097c5719a985080b07ec769c9d18a919735224cbcf791c4cb557409a5d`.

All paths below are worker-relative. Runtime/source receipts are under `.claude/scratch/F-X401-evidence/`. The reviewer did not invoke Cargo, a product binary or any target operation.

## Production correctness and complete caller invariant

At `crates/rdocx-oxml/src/document.rs:15018` the first body Start section now collects every actual section declaration through the existing local helper with an empty inherited comparison. It derives actual inherited namespace pairs from the supplied rich word_prefixes, overlays existing explicit owner_bindings, then actual locals. This preserves exact contract precedence, including a local declaration redundant with inherited scope but conflicting with an explicit owner. Typed parsing still receives the same already computed prefixes, actual root event, reader and optional arguments. The broad document-to-body transport at15413 remains unchanged, as do all other body content branches.

At `crates/rdocx-oxml/src/revision.rs:2327` the PriorSectionProperties action separately merges the revision reader's actual inherited decoded map with every nested section declaration. There is no independent explicit owner operand to invent. Other revision actions, constructor admission/fallback, retained record bytes and typed result construction remain exact. No metadata error or new parser is introduced.

The local validation point remains after existing word_prefixes_at. Both helpers consume the same immutable actual event and known decoded context. Required XML/declaration errors still arise through existing attribute handling. Added vector/string ownership is proportional to actual declarations, not a new Source allowance or allocation-free theorem. No production unwrap, indexing, arithmetic, unsafe block or unchecked allocation API is added. Existing merge helpers are concrete, imported or fully qualified, and have real callers without a forwarding abstraction.

The common section parser and writer, root-attribute record logic, page-number scope special case and schema boundary positions are byte-identical outside these two call sites. The PPr observed call/frame remains separately owned by F399. Checked Start remains the integrated F400 adapter. Empty roots still have no opaque children and use the existing root-attribute path. Rootless readers retain only supplied context. The first body section remains selected and later sections use their unchanged opaque path. The prior typed projection and retained revision XML remain distinct products. Thus the repair addresses both actual ordinary boundaries without broadening checked admission, global namespace behavior, public handles or unrelated readers.

## Tests and discriminating assertions

Read all858 added test lines and existing reused observation helpers. OLD and FIXED test-module suffixes are byte-identical in lower document/revision and Native document. The tests do not change expectations to accommodate the repair.

The body test at `crates/rdocx-oxml/src/document.rs:26915` combines four declaration/root locations, zero/one/many real references and two epochs. Literal expected header/footer ID/type/order vectors precede ordinary write/reopen. The output wrapper supplies only canonical w/r, not rel/x rescue bindings. Independent namespace-aware facts require exact foreign header/footer, payload, local shadow/restored sibling and default-namespace child identities and attributes. Protected entity/interior bytes and root-attribute namespace/value facts are separately checked. A second reference vector checks physical order across genuine and opaque references. Expected values come from literal inputs, not the output or repaired helper.

The precedence test at document27130 uses the real existing explicit body reader with rich inherited x, conflicting explicit x and an actual redundant local x declaration. Both no-local and local rows require exact effective URI, real child-local shadow/restoration, one following paragraph and the matching reader-end boundary. This rejects either missing inherited context or treating redundant actual locals as disposable differences.

The reader controls at document27195 preserve first selected Empty section, later raw duplicate, actual root attributes, both Empty and explicit Start/End forms, rootless supplied/bare contexts, following-event positioning and early duplicate-attribute priority over a later malformed child. The ordinary Empty omission versus Start/End raw retention distinction is asserted separately. Existing F400 exact checked admission/preservation and page-number7-to27 controls remain unchanged and are actually run.

The prior test at `crates/rdocx-oxml/src/revision.rs:2539` requires actual Some, SectionPropertyChange/id401/authorAda, exact retained bytes, actual PriorSectionProperties and real h1 before any semantic assertion. Three cases cover inherited x, local x and root attributes. It serializes the extracted typed projection under a wrapper lacking x, checks literal expanded element/attribute/value/count/order facts and protected payload, then reopens and repeats. The independent retained revision record stays byte-exact. A constructor refusal or raw-record passthrough alone cannot satisfy this test.

The Native test at `crates/rdocx/src/document.rs:80286` is a real ordinary package route, not checked replacement. It creates a genuine header, records its actual ID/internal relationship/target and exact header-part bytes, installs the input main part, imports through public Document::from_bytes, then adds a paragraph to force actual ordinary save before package reopen. Both epochs check final section ordinal/ownership, original header ID/type/text, no typed footer, unrelated text, exact original header part/relationship and a literal full foreign element/attribute/count/order vector. The added paragraph and physical emitted main XML are verified. Protected entity/interior bytes remain independent assertions. This consumer already passes OLD and is correctly treated as a preservation control, not repair-detection evidence or Word/Python parity.

## Actual evidence and semantic qualification

Authenticated OLD/FIXED source snapshots, their recorded hashes and exact test applicability. Independently hashed all eight archived lib-test binaries and joined each saved Cargo artifact event to actual compiler JSON with build-finished success=true. All eight report fresh=false. Native builds have html-import/render features in the approved no-default configuration. Exact positive catalogues name every selected test. Result stream hashes match their saved stdout/stderr. These ordinary records do not claim a universal source-role guard protocol, and none is invented here.

| Actual epoch | Artifact SHA-256 | Reached outcome |
|---|---|---|
| OLD lower | e96d176276831355a2fd97fb4d5a97a81f19b5e6f72f2075d58897d57d8286f8 | Body/prior/redundant-local semantic RED, four reader/checked/page-number controls pass |
| OLD Native | e8f9c1a9a8dd9f22355a35f2bfb34ee9aa28570d206b4571e55a5a5300086626 | Complete two-epoch real-package control passes |
| FIXED lower | 450783b1a0b7b0154ca33b9c2ad8380c19afeddfb988a93847fab4929c2b256e | All seven exact bodies pass, complete24 body/6 prior/2 precedence observations and controls |
| FIXED Native | e672fa03a4457b68159ab71cd437688f10d674504ea446d0f1cd23da6651a8b6 | Complete two-epoch package/control assertions pass |
| Body-only revert | f15eff0f0c289e116996a2c9790a7b98d21b0d0d2b6b86aa1260a00447647e0c | Body semantic failure, prior remains passing |
| Body restored | 3aa767ca59a6e1f9f65907571d788c6f5b0c160fbe4fc7ecf9b8f2cc87fc8d54 | Both regressions pass |
| Prior-only revert | 0763cf740a7ee29c4027ed348b0e8177c12b8af0459c5e9fefd1c7f3b531a5f0 | Prior semantic failure after admission, body remains passing |
| Prior restored | 2910e9377d9b35387d810f4f9cfd2d4c25ccae4334e60546ce4abc3dedad2e6d | Both regressions pass |

The actual OLD body frontier is foreign QName custody AFTER successful import, reopen and both typed vectors. It is not the earlier F399 decoy-promotion frontier: this wrapper lacks rel/x rescue bindings. OLD-body.stderr preserves that distinction. OLD-prior.stderr first records actual admitted/raw-exact prior, then Unknown(x) on projected x:headerReference. OLD-precedence.stderr shows the redundant local wrongly staying urn:explicit instead of urn:inherited, after its first explicit row passes. These are real semantic detections, not exit101 credit, malformed setup or a fabricated Native RED.

The body-only and prior-only source manifests each differ from FIXED at only their named site's exact OLD source file, with all tests and other repaired site retained. Both restored source manifests return every Rust hash to FIXED and match current frozen source. The actual other-site passing controls during each revert distinguish independent fault policies. Final restored lower2910e937 passes both body/prior bodies with complete markers and one-passed footers. Prior successful Native FIXED evidence remains applicable through exact restoration of its dependencies/source/input/configuration, without claiming another Native execution.

## HLD and final boundaries

All four HLD hunks match current implemented intent: namespace precedence and preserved Empty/rootless/duplicate contracts in04, ordinary Native/prior projection semantics without new API in10, precise local evidence and two independent sensitivities in12, and bounded mechanism with pending final gates in14. They describe current intent, not an assertion that final qualification already ran. F399's own PPr/styles/integration source lease and complete original composition remain separate.

A1-A7 have the source-bound local evidence described above. Full correctness/contract/panics/OOXML/tests/structure assessment finds no supported defect or smell. Strict joint checks running independently are not assumed successful. Static baseline78677229 remains an input/source inventory, not future output proof. Final F399 complete matrix, actual installed ordinary Python smoke, Word/schema, all49 deterministic hash observations, integrated full verification and sprint acceptance remain pending. No feature completion or provider status is declared.

Only this assigned worker report was written. No source/test edit, compiler, target, product execution, held-tree or excluded investigation occurred.

END. Review lease released after required exact-report prose and whitespace checks.
