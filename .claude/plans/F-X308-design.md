# F-X308, Reduce binary size and tune build profiles

**Status**: completed
**Sprint**: S96.1
**Size**: L
**Depends on**: F-X284

Canonical design approved by Root after actual bounded independent reviews and semantic closure. Delivery remains pending and unclaimed. No source edit or execution follows. Frozen nonauthoritative proposal inputs and SOURCE_PINS.json are retained under `.claude/scratch/S96.1-design-inputs/static-design-batch-b-1` at capture HEAD2c7b0057. Revalidate affected source against the eventual consumer Base, especially F-X285/F-X286 and F-X290 integration, before claim and affected execution.

Q-S961-03 keeps all 26 stories in S96.1. This overrides F284's earlier capacity deferrals, not its source-fact caveats. Q-S961-04 retains the original four TOC sources and their missing proof. Q-S961-05 requires F286 repair before close, with no new carry. None approves a public API, profile, feature or output delta. Focused real work-count and functional diagnostics may coexist with other builds. Every qualifying elapsed/RSS observation runs once in the consolidated final campaign with authenticated ordinary artifacts, original cohorts/orders/thresholds and fresh host admission. No private size, counter or loaded-host observation is a timing pass.

## Problem

32 TTF inputs total9,344,052source bytes in bundled_fonts.rs36, but source embedding is not actual LTO retention in each artifact. bundled_font_database at font.rs4237 copies/parses every input per construction, with F300 separately owning database reuse. Word has unconditional render/HTML dependencies, PPT binds scraper to default-template, ICUauto+compiled_data and incompatible duplicate miniz versions exist. Release already usesopt3/fatLTO/oneCGU/strip. External target sizes/PGO percentages are unqualified.

## Spec reference

- docs/hld/15-build-and-toolchain.md, Deterministic rendering, Feature flags, Packaging, Dependency policy, Embedded font inputs and consumer recipes.
- docs/hld/03-architecture.md, neutral dependency DAG and font ownership.
- docs/hld/08-rendering-spec.md, font identity and shaping/line-break semantics.
- docs/hld/10-bindings-spec.md, published Native/WASM feature surface.
- Locked fontdb0.23.0 FaceInfo811/Source864/push_face_info587 and ICUsegmenter2.3.0word.rs386. F284confidence table remains attributed.

## Approach

This is a staged artifact/build story, not one blanket release-flag change. Close each stage's genuine artifact/correctness proof before adopting it. Preserve all32 exact decoded faces, order, family/style/collection/variation metadata and licenses. Store losslessly deflated built-in payloads with known exact decompressed lengths/SHA and initialize immutable per-face decoded storage once. Keep public bundled_font_data()->Vec<(&'static str,&'static[u8])> unchanged: explicit calls may materialize all32. FontManager uses a private precomputed exact metadata table and fontdb::push_face_info instead, so data is decoded on the first actual face-data request, not necessarily the first shape. Generated metadata must be verified against actual original TTF readers for all fields and coverage. Existing fontdb Source::Binary requires its existing Send+Sync AsRef trait object, not a new project trait. The concrete lazy source lives in existing bundled_fonts.rs and shares F300's immutable database. No caller/system/embedded bytes join a process-global mutable cache. F300 remains owner of immutable database construction and exact shaping indexes. F301 remains owner of public media/caller-font representation choices. This story owns compressed built-in representation and target build recipes, not those public Vec-to-Arc decisions.

Built-in compressed bytes are fixed producer inputs, not untrusted document
data. Existing `AsRef` and public new/Default/all-font surfaces have no decoder
error channel. The deterministic constructor's Result does not solve that
boundary, and coverage fallback can swallow a selected resolve error. A checked
producer must establish the exact fixed asset/decoder/state/flags/output/target
invariant before any infallible lazy source can be admitted. Source inspection
alone supplies no such proof. A reachable valid-ordinal decode failure cannot
be converted to panic, empty data, None or another font. If the finite proof
fails, eager preparation or an explicit API/representation alternative needs
its own closed contract. No alternative is selected here.

Proposed additive default-on Word render/html-import feature boundaries preserve ordinary Native defaults. wasm crates are named size-profile consumers, but their current exported functions remain enabled in their current default recipe. An explicit reduced artifact may omit rendering/import only with the API choice below. PPT separates html-import from default-template, preserving current defaults and from_html availability when default-enabled. No bindings/wheel method disappears accidentally under Cargo default-off unification.

ICU LSTM-only selection is conditional on exact old/new UTF8 boundary vectors and resulting line opportunities for Thai/Lao/Khmer/Myanmar plus Latin/CJK/mixed punctuation/combining text and protected split cases. Keep the oldauto route until those proofs close. Do not infer equivalence because the later SA filter discards CJ boundaries. Dependency miniz unification requires compatible upstream constraints and identical compression semantics. no forced incompatible patch or duplicate removal by fiat.

Propose separate release-cli and wasm-size profiles with every flag and artifact recipe explicit. release-cli inherits release and uses panic=abort ONLY for the two standalone CLI binaries. Wheels/cdylibs retain unwind and FFI contracts. wasm-size proposes opt-level=s followed by the currently pinned wasm-opt flags, with paired size and render-speed acceptance before adoption. musl-only mimalloc is a proposed target-gated CLI allocator, not a wheel allocator. PGO is a final source-pinned study after all algorithms land, never a hidden flag or claim from training-source performance. The approved target-specific directions below still require exact recipes and evidence before adoption.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Built-in fonts | bundled_font_data and FontManager::new/new_deterministic | Exact32decoded sources, F300immutable registry/order/IDs, same error policy | Cold, firstface, allfaces, clonedmanager, caller overlay |
| Feature graph | rdocx/rpptx plus two wasm Cargo recipes | Default public surface preserved, explicit reduced profile | Native no-default, wasmexports, wheels/CLIs |
| Segmentation | multilingual_break_opportunities in font.rs4143 | Exact effective boundaries/linebreaks, no text/script shortcut | Latin/CJK/SA/mixed wrappers |
| Profiles | cargo release-cli/wasm-size and release workflows | Identified flags/toolchain/target/allocator, wheelsunwind | Build, packagedartifact, panic/error, cold/steady render |
| PGO/deps | WorkspaceCargo/lock and actual release producer | Only compatible versions, exact train/instrument/use identities | Sourcefixed train/holdout/ordinary comparison |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Font API | Public static-slice signature remains. Decompressed bytes/hash/IDs/stylefallback equal | bundled_fonts.rs36/fontdb0.23 Source | A308-1 |
| Feature API | Defaults preserve current exports. Explicit reduced artifact has separately approved missing operations | rdocx/rpptx/wasm manifests/lib | A308-2, Q-S961-10 |
| Errors | No FFI abort, no new user-input panic, no changed malformed font/segmentation allowance | Existing constructors and actual caches | A308-1/4 |
| Numeric/build | No inferred percent targets. Size is measured released-file bytes, startup/render separately | ExistingreleaseprofileCargo145 | A308-5/6 |

## Dependency readiness

F-X284 is actually done at its integrated local provider checkpoint f04357ff, with the complete reviewed ranking and final rider debt preserved. Approval alone is not implementation readiness. Shared owners must acknowledge the final canonical contracts. F285/F286 memory/Source protocols and F291/F294 comparison ownership are not replaced. No new formal dependency is silently added by a shared file or final evidence requirement.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|
| A308-1 | Every32face, variable/TTC/caller/system/embedded and malformedcontrol | Exactdecodedbytes/metadata/selection/glyphs, realbounded perface decode, no changed first error | FontManager/all exports | fx308_builtins_are_exact_and_lazily_owned | Licenses/package/hash/pixels/font corpus and F286 memory |
| A308-2 | Currentdefaults, explicitreducedfeatures, wasm featureunification | ExistingdefaultAPIs present, approvedreducedsurface only, no danglingdeps | Native/WASM/bindings/CLI | fx308_feature_consumers_have_exact_surface | Semver/API/typing/wasm/no-default/package union |
| A308-3 | SA fourlanguages+CJK/Latin/mixed/combining at same bytes | Exactold/newboundary+linebreakvectors before any LSTM adoption | Both layoutfamilies | fx308_segmenter_boundary_equivalence | Deterministic corpus and unchangedhashes |
| A308-4 | CLIpanic/error and wheelPythonexception/control | Correcttargetpanic/allocator, ordinary user errors preserved | twobins, cdylibs, wasm | fx308_profiles_do_not_cross_ffi | Actual release-target smoke/artifact provenance |
| A308-5 | Matchedsource release/CLI/wasm matrices | Actualcompressedartifact sizes and decompressedpayload counts, no stale target | Packagedcrate/wheel/CLI/wasm | fx308_artifact_size_inventory | Consolidated paired size/startup/render/RSS protocol |
| A308-6 | Compatibledependencyupdates or PGO study | Completeconstraints/ordinarysemantics and heldout results, no hiddenprofile | Build/exports | Existing dependencyandoutputcontrols | Reviewed profiledecision and finalfullunion |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| Font demand | Firstrequestoneface vs explicitall32 | Realdecodecount, exactfacebytes and deterministic IDs | Public all-face API secretly forcesall at managerstartup |
| Features | Default/full/reduced on native/wasm and namedwheelrecipes | Exactexports and loadability | Cargo featureunification accidentally removesmethods |
| Segments | Thai/Lao/Khmer/Myanmar, mixedCJK, same byteboundaries | Exactvectors/output | SA-filter used as unprovedLSTM equivalence |
| Profiles | CLIabort vs wheelunwind, musl vs nonmusl | No allocator/panic policy leaks | Global panic=abort or mimalloc on everyconsumer |
| PGO | Heldout corpus and exact source-aftertraining | Real identified build/outputs | Trainingtime or diagnostic binary called ordinary |

## Rejected alternatives

- Stale target file sizes and quoted savings are not acceptance evidence.
- Compressing all inputs then eagerly decoding at every manager construction does not satisfy the lazy claim.
- Layout dependency presence does not prove which bytes survive LTO.
- Forced incompatible miniz/read-fonts versions are not dedup.
- RemovingCJ based only on laterfilter, abortingFFI or hiddenPGO/allocatorflags is rejected.

## Test plan

**Test gate, verbatim**: artifact size receipts plus regression with the hash harness unchanged.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local | Regression/count | Existing bundled_fonts/font/Native/PPT modules and wasmtests | All32exactbytes/metadata, actualfirstdecode/copy work after functional success |
| Local | Compatibility | Existing binding/stub/CLI/WASM carriers | Concrete defaultandexplicitfeature operations, same errors |
| Before profile adoption | Artifact receipts | Sourcefixed release/CLI/wasm/allocator/dependency matrix | Fulltoolchain/flags/buildexit/archive/payload identity, actualsizes, no defaultprofile substitution |
| Final | Consolidated qualifying | Allalgorithmicrepairs integrated, originalelapsed/RSS protocols plus size/rendercohort | Everyrawsample, actualknown profile, no guessedpercentage |
| Final | Risk | Fullfontlicense/corpus/package/semver/WASM/typing/hash union | No FFI/error/outputregression |

Use existing test modules and integration entrypoints. No extra test binary, binary fixture, worker-wide suite or per-story external oracle campaign. Deterministic work controls count actual completed scans, copies, decodes or jobs, not constant function-entry tokens. A source compile failure is not semantic RED. Public success and full semantic checks precede the intended old-source work failure. Final measurements preserve each original ordinary baseline and full public boundary.

## HLD impact

- docs/hld/03-architecture.md
- docs/hld/08-rendering-spec.md
- docs/hld/10-bindings-spec.md
- docs/hld/12-testing-strategy.md
- docs/hld/15-build-and-toolchain.md

## Risk routing

Bundledfonts/assets/licenses, newfeatures/defaults, dependencygraph, publicAPI, layout/shaping, WASM/PyO3, performance/profile/publication rows apply. All32source licenses remain packaged. Target-native artifacts need explicit successful producers and postinstall/payload proofs. Size and elapsed/RSS are separate, with every qualification consolidated. The exact fixed-asset infallible boundary is selected below. Actual decoder/constants/target promotion is a hard implementation gate, with the old provider retained on a failed proof and no new valid-input panic permitted.

Any new retained cache or work owner must be reconciled with the existing F286 ordinary/private equivalence, omission, calibration/history and capacity accounting before implementation of that representation. It is not renamed mandatory, omitted from census or granted Source credit by this draft. Transient parallel work must be released at public return. Root owns any necessary closed F286 composition amendment, preserving every failed receipt and the user-required repair-before-close decision.

## Hash harness

All49keys/7pixels unchanged. Font decoded bytes, selected face/IDs, glyph layout and segmentation must be exact. Build profile, compression and allocator choices do not authorize a behavioral delta. F306 PDF and F307 container changes are separately labeled and consumed before the F308 comparison. Artifact size reduction is not hash normalization.

## Implementation checklist

- [x] Root selected the exact whole source/feature/profile/observation contract and F286 amendment below.
- [x] Revalidate source pins, actual dependencies and shared file leases before claim.
- [x] Freeze bounded source/config/input and genuine predecessor work/functional controls before the repair.
- [x] Implement only the closed mechanism in existing files. Preserve mandatory readers, error order, atomicity and ownership.
- [x] Run unique affected local RED/GREEN controls and scoped checks, with actual build/artifact/semantic outcomes recorded separately.
- [x] Update exactly the HLD worklist, then obtain an actual independent microscope.
- [x] Integrate applicable local evidence with final numerical, memory, public/typing, schema, WASM, archive, hash and pixel debt explicit.

Checklist note, 2026-11-13, claude INT at batch integration: the local items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f308-impl-1`. The private overlay pieces are pending in the F-X286 overlay (f95fa0d8), and the declared final debt, wasm-opt 125 sizes, shipping wasm32 decode, the runtime export comparison, the rdocx-wasm-core recipe, paired opt-in profile measurements and the fx220 corpus tests in the canonical tree, stays pending at the sprint gate.

## Contract closure

No public operation is inferred from a similar name. Every changed producer is mapped below to its actual consumer and observable failure/positive controls. Unknown optional proof declines to the existing complete path. A prefix or cache hit never supplies missing Source, Field or resource authority. No method, budget or threshold is implicitly changed by this proposal. Old reported times, estimated memory multiples and stale target sizes remain external claims, not current evidence. Unresolved rows below block approval where marked.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-10 | F308 A2, Native/WASM featureconsumers | Recommend preserve every current default API and add explicit opt-in reduced WASM artifacts. Do not remove current toPdf/toHtml exports by changing a default recipe. Any intentionally reduced published surface needs an exact version/feature contract | Approved by the user in the consolidated answer. Technical closure remains required. |
| Q-S961-11 | F308 A4/A5, releaseCLI/wheel/WASM | Recommend CLI-only abort, wasm-size opt-in until paired speed/size proof, muslCLI-only mimalloc. Wheelunwind unchanged. Select actual release recipes only after target evidence, no globalprofile swap | Approved by the user in the consolidated answer. Technical closure remains required. |

| Q-S961-12 | F308 A1/A5, built-in font packaging | Recommend checked losslessly compressed font assets under the existing crate fonts directory with exact32-source inventory, original TTF/license custody and package inclusion. This adds asset files but no crate/module/codegen parser. Root must reconcile explicit new-file authorization and shipped-source size before approval | Approved by the user in the consolidated answer. Technical closure remains required. |

The complete finite source contract below closes design choices and exact callable/feature/recipe scope. Actual fixed-asset promotion, compiled exports and candidate LSTM/miniz/allocator/PGO outcomes remain implementation/final evidence, with exact old provider/default retention on refutation. They are not user questions or assumed successful optimizations.


## Reviewed fixed-font preparation input

Root adopts the bounded source facts in
`.claude/scratch/S96.1-design-inputs/f-x308/font-decode-contract-closure-1/REPORT.md`,
SHA256 `4c656252b4a4857c74232de5f0a5bbbbcd171d2b1af0e41a00244d81aff80d19`.
Actual independent review
`.claude/reviews/F-X308-font-decode-contract-pass-1.md` reports0defects
and0smells within this preparation. All32 original TTFs and14 license/notice/
subset files are authenticated. No font parsing, decode, asset generation,
product execution, target proof or size observation follows.

Keep the actual locked fontdb0.23 parser's complete FaceInfo fields, accepted
collection indices, defaults and insertion order. `push_face_info` skips
parsing. Therefore generated metadata must be compared to the original real
parser before replacing it. A single authentic Binary source owner and decoded
Arc per physical original source must also be the F300 selected-byte owner.
Caller-only retrieval uses the outer registry get path without initialization.
The explicit public all-font API may materialize all32. Debug is an actual
AsRef byte request and cannot depend on a hidden preparation convention.

The finite decoder proof must bind exact future encoded constants, original
hashes/lengths, locked decoder/features/cfg and supported target paths. Require
fresh state, complete zlib stream, initialized output of exact original length,
out_pos0, nonwrapping output, checksum enabled, Done, full input consumption,
exact output length and original-byte equality. Distinct32/64-bit paths and
relevant cfg need actual bounded proof or reviewed source coverage. No host-only
roundtrip is universal evidence. The later fixed candidate inventory supplies actual encoded hashes.
Shipping promotion and complete font metadata remain pending. The earlier
source packet retains its original null hashes as historical evidence. No asserted unreachable error
is approved by this preparation.

Q12 authorizes the new sibling asset files and package work subject to the stated evidence. The existing
manifest includes TTF/license/notice/subset files, not proposed zlib files.
A direct decoder edge remains an unselected design decision despite an existing
workspace/transitive lock entry. Retaining both source forms may enlarge crate
archives. Linked release size, decode work and RSS are separate observations.
Account registry metadata, Binary/control owners, slots, actual decoded buffers,
held selected/output edges and transient decode/conversion storage under F286.
No process-lifetime root is relabelled a freed document buffer or omitted saving.
F308 remains a draft. The approved policy directions still need qualified assets, a reviewed contract and the original final gates.

Q-S961-10 decision. Keep current default WASM exports. Allow a separate opt-in reduced recipe after its exact export and version contract passes review.

Q-S961-11 decision. Allow CLI-only panic abort, opt-in WASM size tuning and a musl-only CLI allocator experiment. Preserve wheel unwind and require measured adoption gates.

Q-S961-12 decision. Allow compressed built-in font asset files with exact decoded-byte equality, original source and license custody, and passing packaging and rendering checks.

### Existing WASM recipe boundary

The current Word WASM implementation exports `toPdf`, `toHtml` and
`toHtmlFragment` without feature guards. The PPT WASM default feature list
is empty. Its existing optional `render` feature enables `toPdf`, and its
dependency still enables `default-template`. The ordinary CI builds use
wasm-pack 0.15.0, wasm-opt 125 and no render feature override. Preserve and
verify the ordinary Word and PPT export inventories separately from PPT's
existing optional render recipe. An opt-in Word reduction requires an
explicit export removal list, generated TypeScript and runtime export checks.
Do not count PPT's already absent default PDF method as a new size saving.

The existing manifests set `-Oz`, `--enable-bulk-memory` and
`--enable-nontrapping-float-to-int` for their release wasm-opt stage. A
size profile candidate must show which flags it actually uses and record
both pre-optimization and final optimized bytes. Keep the existing CI
artifact and version expectations as the ordinary comparison. Reduced
artifact identity and version policy still need technical review.

### Fixed candidate asset inventory

Private candidate assets are retained in
`.claude/scratch/S96.1-design-inputs/f-x308/encoded-font-candidates-1`.
The manifest binds all 32 includes in current bundled_font_data order,
original lengths and hashes, encoded lengths and hashes, Python and zlib
producer identity, and all 14 license, notice and subset records. Its
SHA256 is
`8663ae7a43060a59c7e2f4a1ab3f616c0adbd5798ebe56114c07b2a8f030919e`.

The originals total 9,344,052 bytes and these candidates total 4,784,354
bytes. Two compression calls agreed for each face, and Python zlib
decoded each complete candidate with exact original-byte equality and no
unused or unconsumed input. This establishes the producer and byte inventory
for the private candidates. The locked miniz decoder, target coverage,
fontdb metadata, actual archive inclusion, linked artifact and memory
qualification still require their own evidence. No asset has been added to
the shipping source tree.

The reviewed fixed-buffer probe then ran against the selected existing
miniz 0.9.1 library on aarch64 macOS with Rust 1.97.1. Custody is under
`f-x308/fixed-font-miniz-experiment-1` in the same design-input directory.
Its manifest is
`3749dfb19b07c2272e61af6c03af549bf0c016ce8544f3136ccc6c4b491c678e`.
All 32 complete candidates returned Done, consumed the entire input and
produced exact original bytes in the fixed output buffer. Across 96 altered
inputs, checksum mutations returned Adler32Mismatch and truncations returned
FailedCannotMakeProgress. Trailing-byte controls returned Done with one
unconsumed byte, which the complete-input predicate rejected.

The first compile failed because the system linker could not read the
dependency's LLVM 22 bitcode. The same source and pinned dependencies linked
with ThinLTO on the second compile, then the probe exited zero with all 32
rows present. Source, input, compiler and selected dependency hashes matched
before and after. Preserve both compile receipts and the actual run output.
This is the host fixed-asset observation. Shipping integration, 32-bit and
WASM coverage, metadata, infallible error ownership and ordinary artifacts
still require their qualified evidence.

The original-face metadata diagnostic used locked fontdb 0.23 and the
same load_font_data order as bundled_font_database. It returned 32 faces
and 32 exact source-byte/index joins. Raw output and producer custody are
retained under `f-x308/original-face-metadata-1`, with its independent
observation review in
`../reviews/F-X308-original-face-metadata-observation-pass-1.md`.
Private FACE_METADATA.json extracts the reported index, PostScript name,
families/languages, style, weight, stretch and monospaced flag. Its hash is
`7533d33d5a5526a5b8ac792378a67e6266372b76f68837cc6bf096c49b7e7a08`.
Preserve the observed weight 100 for the four final Noto subsets. A regular
filename or fallback label does not authorize replacing that with 400.
Shipping constants and their source/runtime identity checks remain due.

A private package-size model retained all original fonts and legal files
from the released oxml-layout 0.15.0 archive, then added the 32 encoded
candidates. With deterministic gzip level 9 it measured 9,686,196 bytes.
Its basis and output hashes are under `f-x308/package-size-model-1`.
This model uses the old archive's source and manifest. Actual current
source, generated metadata, package inclusion and Cargo archive checks
still decide the final package limit.


### Actual wasm32 fixed-font decoder observation

The source-reviewed successor2 private probe compiled for actual
wasm32-unknown-unknown against the retained miniz0.9.1 release rlib and ran
in Node24.16.0 on this Mac. Compilation and Node exited0. All32 initialized
exact-size positive outputs equal original TTF bytes. The96 altered-input
controls fail the complete acceptance predicate. Trailing-byte cases still
return decoder Done but fail full input consumption, not decoder status.
Two invalid selectors return before decoding. There are128 decoder calls and
130 exported probe invocations. No timing/RSS/ship-size credit follows.

Custody is `f-x308/fixed-font-wasm-probe-2` under the existing design-input
root. The original11-member observation manifest is
`e9795e7510c9e548e301fb9ee419505b426bcefb0a897f17eaecf2213d21d5e4`.
The probe contains original AND encoded assets and its14,263,142-byte size
is not a shipping size. Original source review1's signed-sentinel defect and
clean source review2 are preserved. Actual observation review1 records one
custody-label defect: the mutable pins_before dictionary gained generated
WASM after compile. It is not a precompile artifact pin.

The unchanged original receipt and retrospective
POST_OBSERVATION_PIN_LABEL_ERRATUM.json distinguish104 guarded source/
preparation paths through compile from105 including generated output before/
after Node. The original tool-command transcript supplies sequencing.
No immutable historical stage snapshot or complete old dependency producer
is invented. Actual affected observation review2 in
`../reviews/F-X308-fixed-font-wasm-observation-pass-2.md` closes the
interpretation with zero new defects, preserving the original historical1D.
No rerun was needed and no current positive/negative outcome was relabelled.
Shipping decoder/constants/metadata/feature/target promotion and full final
qualification remain separate. A decoder/version/cfg change invalidates only
its affected proof, never converts this0.9.1 observation to another version.


### Derived FaceInfo data audit

The later derived FACE_METADATA.json is not a member of the old seven-member
metadata observation manifest. Its separate actual audit
`../reviews/F-X308-derived-face-metadata-pass-1.md` has zero defects, smells
and nits. All32 rows match the retained raw output in every printed metadata,
source-index and ordinal field. SHA256 is
`7533d33d5a5526a5b8ac792378a67e6266372b76f68837cc6bf096c49b7e7a08`.
The initial whole-file include scan caught two test-only sources and the
corrected production-only scan is disclosed. This is data-to-output audit
credit only, without a new parser run, runtime Source owner, generated table,
shipping target or complete build-provenance qualification.


## Whole-contract approval and exact selected build surface

Root selects the complete full-build contract in
`.claude/scratch/S96.1-design-inputs/f-x308/full-build-contract-5`, REPORT
SHA256 `27fcdb925611b0959e3eccab8b81caa2c1c26dfea5c9cece843602d05239699b`.
Original full review1 found D308-F1, missing lazy registration/selection
transport. Review2 closes that and records introduced D308-O1, missing lower
observations. Review3 closes O1 and records D308-P1, private Python registrar
visibility. Actual affected review4
`../reviews/F-X308-full-build-contract-pass-4.md` has zero defects, smells and
nits after the exact pub(crate) correction. No whole audit or old diagnostics
were repeated. Earlier findings, failed source/custody assertions and original
host/WASM/metadata observations retain their own exact scopes and raw receipts.
The following complete finite selected source/consumer/recipe clauses are
normative. Their proposal language is selected by this paragraph, with actual
artifact promotion and measured candidate adoption still pending.

## Exact crate-private registration and selected-byte bridge

Successor3 remediates ended review1 D308-F1. All three functions below live in EXISTING bundled_fonts.rs and are crate-private, despite that module itself being public. No new public shipping API, module, trait or field is introduced:

```rust
pub(crate) fn register_bundled_faces(db: &mut fontdb::Database);
pub(crate) fn registered_bundled_ordinal(
    source: &Arc<dyn AsRef<[u8]> + Send + Sync>,
) -> Option<usize>;
pub(crate) fn bundled_font_source(ordinal: usize) -> Option<Arc<[u8]>>;
```

`bundled_font_source` is the ONE selected decoded-byte helper name. The other two operations register and recognize its real owner, not competing decoded helpers. They do not forward without work. They construct real FaceInfo or verify actual registered Binary identity. The earlier module-private bare fn and missing registration transport were insufficient and remain preserved in packets1/2 and actual review1.

One private concrete `LazyBuiltinSource` has encoded `&'static[u8]`, exact decoded length and `OnceLock<Arc<[u8]>>`. Its existing-trait AsRef implementation returns the initialized slot's actual slice, using the SAME admitted fixed decoder as the selected-byte helper. Source has no caller-font input or independently mutable selection key. It is source-specific owner/decode work, not a forwarding wrapper. Existing fontdb already requires the Send+Sync AsRef trait object.

A single private OnceLock in bundled_fonts.rs owns a fixed32-row registry. Each row is the concrete tuple `(Arc<LazyBuiltinSource>, Arc<dyn AsRef<[u8]> + Send + Sync>)`. Create the erased Arc by coercing a clone of the row's typed Arc ONCE at registry initialization. Both edges reference the SAME allocation. There are32 wrapper allocations and two registry strong edges per row, not64 independent wrappers. Additional fontdb Source clones are separately counted edges. The typed edge reaches the slot without a downcast. The stored erased edge supports direct Arc::ptr_eq against the actual fontdb Binary source. Fixed encoded/length/family metadata use the original public32-source order. No global caller/system/embedded data is inserted.

### Registration, without AsRef or decoded owners

The current sibling `font.rs::bundled_font_database` at4237 creates the existing fresh Database and calls crate::bundled_fonts::register_bundled_faces(&mut db) instead of public bundled_font_data plus load_font_data. When the actual F300 base is integrated this happens ONLY in its actual cold base initializer. The helper obtains the same registry, iterates the exact admitted FaceInfo metadata order and calls real fontdb::Database::push_face_info with ID::dummy, the CLONED stored erased Arc as Source::Binary, exact source face index, families/languages, PostScript name, style, weight, stretch and monospaced. push_face_info587 supplies the actual new ID and does not parse/request bytes. No call to source.as_ref, load_font_source or bundled_font_source occurs in normal compressed registration. Thus slot initialization count remains0 after database construction absent actual data demand. No FaceInfo owned by the database is a clone of an unrelated new byte wrapper.

Current actual metadata observation is32 sources/32 faces, including final four subset weights100. Array/metadata/ordinal association is fixed producer material and must be verified against the actual original parser before promotion. Do not invent a row on parse failure, silently drop a face or assume ordinal equals face index. The actual observed face index is stored separately. A future source/TTC change requires new original-source/metadata/decoder admission, not this32-row assumption extended by prose.

### Recognition and selected access, without a second copy

`registered_bundled_ordinal` uses outer REGISTRY.get, NEVER get_or_init. If absent it returns None. If present, compare the actual Binary Arc to stored erased Arcs in row order and return the exact matched source ordinal. No AsRef, bytes/hash/family/FontId/metadata equality or pointer reconstruction is used. It may perform up to32 actual identity comparisons, which are real work. Unknown/caller/file/shared-file sources retain the complete old path. The helper supplies only a fixed built-in owner association, never OOXML Source or Field authority.

At actual `font_data_for_face`4245, retain db.face(id), its actual face_index, existing memory_face_data ID hit and current same-Binary source sharing scan/error/ordering. Only where that old path must materialize source bytes, recognize the registered actual Binary Arc. On Some(ordinal), call bundled_font_source(ordinal) and install/return that actual slot Arc. A valid association implies the fixed ordinal is within32. A valid decode is not converted to None or copied through a second AsRef fallback. On no association, retain the actual old `Arc::from(data.as_ref().as_ref().to_vec())` fallback and all File/shared-file behavior. No face-index/variation/synthesis result is substituted from ordinal metadata.

`bundled_font_source` first checks the fixed asset array ordinal, returning None for out-of-range BEFORE registry initialization. For a valid ordinal it gets the same registry's typed row, initializes its one decoded slot on actual first demand and clones that actual Arc. No second selected-payload OnceLock exists in font.rs. The decoded getter and trait AsRef share one slot. Exact fixed decode/infallible-boundary promotion remains the hard gate below, this signature does not create an error channel or authorize swallowing a valid failure.

The public bundled_font_data signature/order/labels remain unchanged. It explicitly requests all32 and may initialize all32 slots. To return static slices, borrow the typed rows from the ACTUAL process-lifetime registry reference and each permanent slot, then construct the return Vec. Do not borrow a temporary cloned Arc and pretend it has static lifetime. Debug of fontdb Source actually invokes AsRef and is a legitimate demand. Caller-only new_with_fonts1697 builds its fresh caller DB and the recognition helper's noninitializing get cannot create this registry/base. Normal1488 keeps existing system-discovery order/policy, deterministic1510 does not discover system fonts.

### Complete current consumers and F300 composition

The concrete shipping call sites are (1) font.rs4237 registration, (2) the Binary materialization branch in font_data_for_face4245, (3) public bundled_font_data in the same module, and (4) existing fontdb AsRef/with_face_data/Debug requests reached through its registered Binary owners. Helpers and concrete source fields remain inaccessible as a public shipping API. Existing raw face/index/metrics/shaping selection still consumes actual bytes and does not gain a second database authority.

F300 WITHOUT F308 remains its exact approved uncompressed tuple: actual real load_font_source of static slices in original order, stored SAME Binary Arc and once-per-source selected heap owner. It need not call any F308 helper. F308 WITHOUT integrated F300 can call register_bundled_faces from the current per-manager fresh bundled_font_database, it shares only the physical lazy sources and registers fresh metadata, not a falsely implemented F300 shared DB. With BOTH integrated, F300's actual cold base initializer uses register_bundled_faces, clones only base metadata as before, and replaces its old raw selected-owner table with THIS registry's exact registered-source recognition/selected slot. The database owner remains in font.rs, encoded/lazy source ownership remains in bundled_fonts.rs. Do not leave old selected slots populated beside new slots, manufacture a second source, require a formal new edge or claim F300's existing work again. Current cold/base and selected-owner controls must be updated by exact source/config applicability for the composed representation.

## Fixed decoder admission and evidence boundary

Keep direct miniz0.9.1 for the initial fixed-asset integration. Add only the existing workspace miniz dependency to oxml-layout where its real lazy decoder is used. Bind exact Cargo features/cfg, source and fixed input/output constants before promotion. The actual32-source encoded inventory is under canonical f-x308/encoded-font-candidates-1, MANIFEST8663ae7a43060a59c7e2f4a1ab3f616c0adbd5798ebe56114c07b2a8f030919e. Decoded source total9,344,052 bytes and candidate encoded total4,784,354 bytes are inventory facts, not a linked artifact saving.

Every valid ordinal invokes a fresh decoder state with initialized output of EXACT original length, output position0, nonwrapping output, zlib/checksum validation and the same reviewed flags. Promotion requires Done, exact full input consumption, exact output count AND original-byte equality for all32. No checksum/truncation/trailing control is converted to success by accepting Done alone. No generalized document codec, dynamic caller input or shared mutable decoder state joins this finite proof.

Preserve actual host experiment compile1 linker failure, recovered ThinLTO compile2 and32/128 observations. Preserve actual WASM32 compile/Node results,128 decoder calls/130 invocations and the two invalid selector observations. The original mutable pins_before journal defect and the retrospective104 compile/105 Node explanation remain distinct. Neither observation proves a new miniz version, shipped library producer, all target configurations or future source constants. Existing native64 and wasm32 work is relevant finite target-path evidence, not a universal portability law. Revalidate affected actual core cfg/word-width/endianness paths and final shipping builds under their real toolchains. No decoder failure can be silently converted to empty bytes, None, another face or a reachable panic on an admitted valid ordinal.

The public AsRef/static-slice/new/Default boundaries have no error return. Therefore the actual fixed-assets/generated-code/decoder/build-target invariant is a hard promotion gate. A source-only report cannot declare that branch unreachable by assertion. If promotion fails for any source or relevant target, preserve that failure and retain the old eager original-byte provider for that artifact until an explicit representation/API alternative is reviewed. A new fallible constructor does not by itself repair existing infallible callers. No API alternative is silently selected here.

## Process-lifetime owner, exact absence transport and F286

The new optional endpoint name proposed for Root adoption is BundledFontSources. It covers only NEW F300 process base/selected owners and F308 wrapper/registry/decoded roots together. It neither renames an original25 endpoint nor implies that every preexisting font allocation is omitted. Existing BindingPieces,31 identifiers/30 mandatory facts and known302-byte/28-ID failures remain. Root adoption/overlay/real calibration and final evidence are required before implementation, no current mode success is inferred.

In the PRIVATE OVERLAY ONLY, use one lower immutable OnceLock<bool> BOUND FACT, and exact one-time `pub fn memory_bind_bundled_source_retention(retain: bool) -> bool`. The setter returns true only for the first successful set, and rejects even identical rebinding. Existing Native memory_policy_install, AFTER resolving its original closure and before any FontManager/free-API demand, calls this with `!memory_omits(BundledFontSources)`. NativeAll/PythonAll include this new endpoint in their explicit composed closure. The lower crate has no endpoint names, environment parsing, independent mode selector or reciprocal Native dependency. The bool is transport of the SOLE existing Native startup authority, not a second policy. Installing this fact does NOT initialize the source registry or base, preserving caller-only noninitialization. Ordinary shipping has no retention flag, setter or diagnostic field.

Missing or rebound fact is invalid private SETUP and fails qualification before product demand. It must not silently choose Normal/omitted behavior, a fallback font or a customer error. The actual controller/constructor/source inverse must prove ordering and binding, not accept a selfasserted boolean. Standalone/PPT companions receive an explicitly recorded bind derived from the SAME resolved Native authority/subject, without adding a reciprocal dependency or implementing another lower selector. Lower unit controls with declared fixture facts do not claim Native/installed policy execution.

With retain=false, branch BEFORE every NEW registry/base/selected get_or_init or Arc/control allocation. font.rs bundled_font_database bypasses the new F300 process base and constructs its actual fresh old eager database. The private register_bundled_faces path iterates the original static TTF inventory and invokes real old load_font_data(to_vec), preserving all actual original fontdb parse/order/metadata behavior. registered_bundled_ordinal returns None without initializing the compressed registry, so font_data_for_face keeps old per-manager sharing/materialization and real held selected FontData results. No global decoded/selected surrogate replaces the omitted roots.

The public FREE bundled_font_data path must consult the same bound fact, not a per-manager flag. Omission returns the exact ORIGINAL static TTF slices/labels via the preserved old inventory, with its original static lifetime, without compressed registry/wrapper/decoded allocation. If a valid direct crate-private bundled_font_source call is made under omission, return a caller-owned Arc of those actual original bytes without retaining it globally, its real copy/conversion capacity is charged. Invalid ordinal remains None without initialization. No normal lazy wrapper can be constructed/carry into omitted mode because policy is immutable for the process and creation is guarded first.

The private omitted source inventory reuses the actual32 original asset files retained by Q12. It is diagnostic source/configuration, not a new ordinary font, new generated substitute or source-history snapshot. Both Normal and omitted modes use the SAME private overlay artifact/configuration. Original static assets included for its eager fallback and their mapped/static/heap effects remain declared. Ordinary versus private Normal calibration must detect any real binary/static/cache overhead, it is not assumed zero or relabelled the ordinary compressed artifact. No public API, policy/read/metric allowance or final subject changes to make calibration pass.

PRESERVE preexisting NORMAL_FONT_DATABASE at font.rs1488-1500 and its once-only system discovery. Its cold construction under omission uses original static TTF provider, while its existing system snapshot/read semantics remain unchanged. Do not rescan system fonts per manager to fake absence or claim all process font data absent. That old snapshot's actual bundled/system allocations and reachability are separately counted as PREEXISTING owner behavior, never new-root savings or hidden replacement storage. Existing font-only deciding subjects remain deterministic and receive no new system/image warm-up or deciding RSS subject.

Census actual new base Database metadata and Source edges, registry fixed metadata/control, both typed+erased strong edges per physical wrapper allocation, all slot/Arc/Vec capacities, live decoded payloads, conversion overlap, generated strings/family rows, each metadata clone and held selected/output edge. Count physical allocations once and logical/root edges separately. Source ordinal metadata/fixed arrays/OnceLocks and the private bound fact have real fixed footprint even when a slot has no payload. Do not claim free None or fabricate allocator headers. Decoded sources live for process lifetime after demand, last Document drop cannot free them. Public static slices legitimately escape and remain backed permanently in Normal, private omission's raw source slices are original permanent inputs, not hidden decoded roots.

Absence controls must cover constructor and registration suppression, direct firstface selection, public all32 free API, Debug demand, clone/base metadata, caller-only noninitialization, namespace-independent genuine selected-byte joins, partial/all demand and lifetime/last-owner histories. An omitted clean final Option alone is insufficient: prove no base/wrapper/slot/selected allocation or carry occurred. Full old mandatory byte/index/face/variation/metrics/glyph/output/error and held/lifetime controls precede saving assertions. F300 alone, F308 alone and composed layouts must each be represented truthfully where built. The original registry/shape/paragraph/EngineMediaRegistry endpoints remain independently controlled from the same startup authority.

Keep all original N/4N/history/loan/drop/activation/absence, mandatory field/private/source equality, ordinary/private calibration, final raw current/peak RSS orders/pairs/budgets and all25 original subjects. New F300/F308 graphs are added to census/All composition, not a second deciding workload. Root's current EngineMediaRegistry amendment stays exact and independent, this proposed new endpoint needs its own actual Root-adopted composition amendment and source/artifact inverse before any omission claim. This packet supplies that finite proposed mechanism but no implemented policy or memory pass.


## Successor4: D308-O1 exact private observation and consumer contract

Actual ended review2 is preserved verbatim as REVIEW_PASS_2.md, SHA256 3792e2f5f5916d4586c9e7c4f90f5094a9300434f78b34e3f7927d8742446072. Its D308-F1 is closed only in its reviewed scope. D308-O1 concerns missing lower observation and installed consumer transport, not missing measured sizes. This successor does not change the three ordinary helper signatures, selected owner, decoded representation, provider selection, feature/profile/dependency clauses, fixed decoder gates or Root's sole policy authority.

### One lower private-artifact diagnostic entry point

Add this exact PRIVATE-OVERLAY-ONLY function in existing font.rs, with its concrete result records defined there and re-exported by existing oxml-layout/src/lib.rs:

```rust
pub fn memory_bundled_font_sources_state(
    manager: Option<&FontManager>,
    outputs: &[crate::output::FontData],
) -> MemoryBundledFontSourcesState;
```

No new module, shipping feature, trait, callback, generic behavior or ordinary API is selected. The result uses public concrete diagnostic records only in the private artifact, so Native can consume their fields without lower-private access. No Serialize derive or new dependency is required in the lower crate. Internally bundled_fonts.rs supplies `pub(crate) fn memory_bundled_registry_state() -> MemoryBundledRegistryState`, using those concrete private-artifact records through crate::font. This internal function reads the actual registry and events and performs substantive observation, not selected-font demand. The public entry point also observes the actual font.rs base, preexisting normal snapshot, optional passed manager and actual outputs.

The following is the exact field schema. All rows contain only scalars, copied fontdb::ID/FontId values or diagnostic vectors of those records. They contain no font bytes, String, PathBuf, Arc, Weak, source object or FontData clone. String values are not needed for allocation-edge census. Exact names/bytes/metadata semantics remain the existing independent mandatory comparisons. IDs are copied without Debug. Native may serialize fontdb::ID using its actual Display implementation, which does not invoke Source::Debug. Each diagnostic vector's actual len/capacity is recorded by the aggregate after its construction and belongs solely to outside-measurement observer cost.

- `MemoryBundledFontSourcesState`: `bound: Option<bool>` from BOUND_FACT.get().copied(), `registry: MemoryBundledRegistryState`, `base: MemoryBundledBaseState`, `preexisting_normal_compiled: bool`, `preexisting_normal_fixed_bytes: usize`, `preexisting_normal: Option<MemoryFontDatabaseState>`, `manager: Option<MemoryFontManagerSourceState>`, `outputs: Vec<MemoryFontOutputEdge>`, `font_events: [usize; 10]`, `counter_overflow: bool`. Missing compiled roots are distinguished from compiled-but-uninitialized roots below. State reads never call the policy setter or assume Normal for None.
- `MemoryBundledRegistryState`: `compiled: bool`, `initialized: bool`, `fixed_registry_bytes: usize`, `fixed_policy_bytes: usize`, `wrapper_size: usize`, `rows: Vec<MemoryBundledRegistryRow>`, `events: [usize; 6]`, `ordinal_events: [[usize; 5]; 32]`, `counter_overflow: bool`. compiled is a constant of the exact private overlay representation, not a mode selector. initialized comes ONLY from REGISTRY.get(). Rows are absent if it returns None. fixed sizes are actual size_of values of the exact registry/OnceLock/bound-fact types, never zero because rows are absent. Record event-counter static storage separately using actual size_of of its declaration.
- `MemoryBundledRegistryRow`: actual ordinal, encoded static pointer/length, declared decoded length, typed wrapper data pointer, erased wrapper data pointer, typed strong/weak counts, erased strong/weak counts, `decoded: Option<(usize, usize, usize, usize)>`. The decoded tuple is actual Arc<[u8]> data pointer, slice len, strong count and weak count. Read decoded ONLY through that actual typed row's slot.get(). No capacity is invented for Arc<[u8]>. Its allocator request/header/padding is unknown here. Cast Arc::as_ptr on the erased trait object through `*const ()` before usize, retaining no reconstructed owner. Typed and erased pointers are expected to join one backing, and their two counts are duplicate observations of that SAME allocation, never additive allocation counts. The exact fixed array has32 rows only if the registry actually initialized.
- `MemoryBundledBaseState`: `compiled: bool`, `initialized: bool`, `fixed_owner_bytes: usize`, `database: Option<MemoryFontDatabaseState>`, `source_rows_len: usize`, `source_rows_capacity: usize`, `source_row_size: usize`, `source_rows: Vec<MemoryBundledBaseRow>`. For F300-alone, each base row has actual ordinal, stored Binary data pointer/strong/weak counts and selected slot tuple as above. Read only the actual approved process OnceLock.get and its existing vector. For F308-alone the F300 compiled field is false and no fictional base exists. For the composed provider, the approved duplicate selected-owner table is REMOVED, so its source_rows_len/capacity are zero and selected owner edges live solely in registry rows. The actual base Database still appears if initialized. The exact source/config manifest records which representation exists. This representation tag cannot change startup omission policy.
- `MemoryFontDatabaseState`: actual database address, size_of::<fontdb::Database>(), face row count, `faces: Vec<MemoryFontFaceEdge>`, `opaque_backing_bytes: Option<usize>` ALWAYS None in this source observer. A face row contains actual copied id, actual index, actual face-record address, family vector len/capacity, Vec<(usize,usize)> of actual family String len/capacity in source order, PostScript String len/capacity and one `MemoryFontSourceEdge`. Source edge has kind0 Binary,1 File,2 SharedFile under the actual fontdb cfg, `binary: Option<(usize,usize,usize)>` for actual data pointer/strong/weak counts, and `path: Option<(usize,usize)>` for actual path encoded len and PathBuf capacity. Borrow faces() and match source by reference. Never call with_face_data, AsRef, source Debug, face parsing, source cloning or font discovery. File has no binary tuple. SharedFile carries both actual fields. Unknown source storage or dependency allocator layout is not derived from these values. family default Strings and private SlotMap capacity are inaccessible fontdb-private data, explicitly opaque and still require actual allocation/profiling/RSS qualification. No lower accessor invents private dependency field access.
- `MemoryFontManagerSourceState`: actual manager address, actual db and base_db database states, `memory_face_data` actual len/capacity and rows `(fontdb::ID, data_pointer, slice_len, strong_count, weak_count)`, fonts Vec len/capacity and rows `(FontId, data_pointer, slice_len, strong_count, weak_count, family_len, family_capacity, variations_len, variations_capacity)`. Observe the actual private members within font.rs. Other manager-owned maps, original file cache, shaping caches and caller/embedded buffers keep their existing separate census obligations. This narrow record does not label them absent or charge them as new process-root savings.
- `MemoryFontOutputEdge`: actual output ordinal in the passed slice, copied FontId, actual data pointer/slice len/strong/weak counts, actual family len/capacity and variation len/capacity. Iterate the actual borrowed FontData slice. Never use FontManager::font_data/all_font_data, which clone payload edges and Strings at current font.rs3983/3999. An empty passed slice means no outputs supplied for THAT observation, not proof that no other output is alive.

Every global read is outer.get ONLY, including F300 base, REGISTRY, decoded slots and NORMAL_FONT_DATABASE. No observing get_or_init, load_font_data, selected-byte helper, AsRef, Debug, Arc::clone, Weak::new/downgrade/clone or manager constructor is allowed. Arc count reads and pointer reads do not own the backing. Actual borrowed records are transformed into scalar diagnostic rows before returning, so this result retains no owner or borrowed product lifetime. Names/addresses are not Source/Field authority or semantic comparator fields. No cache is cleared to manufacture an absent row.

### Fixed finite actual-callee counters, not inferred allocation markers

Use fixed private AtomicUsize arrays and one overflow flag in each existing owner module. No dynamic event log, source history, per-document shadow state or mode lookup. Increment by checked atomic update. On overflow set the flag and fail qualification at collection, never wrap to a false zero or introduce a product error. Fixed counter/fact/OnceLock sizes remain real inline/static cost in every private mode and ordinary/private calibration. Snapshots are taken only after the owned actual operation has joined, outside deciding intervals. Concurrent external font demand makes the process observation inadmissible, not a reason to synchronize or change customer scheduling.

Registry events, exact order0..5: registration function entry, registry initializer entry, registry initializer complete, public all32 API entry, registered-source lookup hit, direct selected helper entry. Entry counters describe actual CALLS, never allocation amounts. Per-ordinal events, exact order0..4: wrapper Arc allocation attempt immediately before the actual Arc::new expression, wrapper Arc allocation complete immediately after it returns, initialized decoder output ready immediately after its exact real buffer allocation and before decoder invocation, fixed decode complete only after all real decoder postconditions pass, selected slot initializer complete only after it returns its actual Arc. Both typed and erased edges come from the same completed wrapper, and coercion does not fabricate a second allocation. REGISTRY initialization is counted only INSIDE the initializer, not every get_or_init invocation.

font.rs events, exact order0..9: actual F300 base initializer entry, its completion, preexisting normal snapshot initializer entry, its completion, omitted old fresh bundled Database constructor entry, its completion, base metadata clone complete, F300-alone selected-byte allocation complete, omitted direct selected helper Arc allocation complete, caller-only FontManager constructor entry. The base, normal and selected events are placed inside their actual successful producer blocks, with allocation completion after the actual operation returns, not at an eligibility branch. The omitted direct helper's actual allocation is in bundled_fonts.rs, so its completion increments the shared font event through a crate-private concrete `memory_note_omitted_bundled_source_copy()` in font.rs. This single diagnostic counter function performs checked atomic update and no source ownership/policy operation. No event is claimed as universal malloc/copy/byte count. Fixed decoded buffers are transient producer memory before the resulting slot owner exists and remain accounted in real implementation profiling/calibration. Unknown internal fontdb allocations remain unknown.

All omission guards from successor3 stay BEFORE real new base/registry/wrapper/selected allocation. Counters are placed at the actual admitted callee bodies and expressions after those guards, so false mode cannot claim absence merely by reporting a clean final OnceLock. Normal/omitted share the same private instrumentation. Direct free API, AsRef, F300-alone selection and composed selection are each represented by their real call paths. In an omitted fresh process, new-root initializer/attempt/completion counts must stay zero across the actual history, while old normal snapshot/old eager per-manager work and operation-owned selected copies may be nonzero and remain explicitly charged. Counters do not prove capacities, allocation byte sizes or successful output on their own.

### Actual Native, Engine and installed collector transport

The pinned Source16 Native `memory_census_observe` is cfg(test) at actual retained document.rs87158. Its scalar BTreeMap at88381 cannot expose this graph in an installed artifact. Source16 PyO3 registers only policy functions at lib.rs138-139 and lifecycle helpers around document.rs15042. Do not claim either existing function already exports this observation.

Select this additional PRIVATE-OVERLAY-ONLY Native entry point in existing document.rs and re-export it from existing Native lib.rs:

```rust
pub fn memory_bundled_font_sources_json(
    documents: &[&Document],
    held_outputs: &[&rdocx_layout::WordLayoutResult],
) -> Result<String>;
```

It first checks actual installed memory_policy_endpoints and the lower bound fact against the derived Native resolved endpoint. None, disagreement, overflow, unavailable expected representation or concurrent/incomplete owned phase is a private qualification failure, never default Normal/customer fallback. For a normal bound state it builds owned serde_json::Value/String through the existing Native serde_json dependency. It calls the ONE lower state API with no manager and empty outputs once for process roots. On actual supplied document roots, it takes existing engine/cache mutexes only to BORROW already present values. No engine/cache creation, layout call, clone_for_staging, save/to_bytes, output accessor clone or initialization is permitted. Record poisoned lock or failed owned phase as invalid diagnostic, preserving its actual state, not a product fix. Complete the diagnostic and drop loans before returning. Same-process pointer joins deduplicate physical backings while retaining explicit root/edge labels and duplicates.

Engine::font_manager is private at engine.rs3078, so Native cannot reach it directly. In the PRIVATE overlay existing engine.rs defines a substantive `pub fn memory_bundled_font_source_census(&self) -> oxml_layout::font::MemoryBundledFontSourcesState` on actual Engine. It calls the same lower function with Some(&self.font_manager) and empty outputs, thereby collecting actual active db/base_db, manager held source and selected FontData edges rather than manufacturing FontData through cloning getters. Its separate existing Engine/context census retains the old reusable-context FontFile/embedded buffer accounting. No other retained FontData slice exists in current RestartCache (actual engine.rs3486) and no new font byte owner is inferred from its FontId trace. This private bridge is necessary to cross the real Engine field boundary, not a shipping getter or another retention selector.

The Native aggregate observes each actual supplied document's present normal and bundled Engine fields and any present staging-origin Engine roots while those actual objects live. It observes already present cached normal/deterministic layout fields through the lower API with their ACTUAL layout.fonts slice. For held_outputs it reads each actual supplied WordLayoutResult.layout.fonts slice directly, never cloning the Arc layout owner to obtain it. Include explicit document ordinal/root role, cached or held output ordinal and actual Engine/manager/database addresses in JSON. A caller that does not supply a held owner cannot claim a complete census of that owner. Temporary local Engines must be observed by the private host while alive using the same Engine bridge, or after drop be represented only by actual event history and documented dead lifetime. No process-root observer can recover a dropped manager or prove an unobserved held owner absent.

Existing Native semantic companions retain their real memory_census_observe BTreeMap and add a SEPARATE owned JSON graph from this entry point for their actual document/clone/held/reopen roots. Do not flatten pointers/capacities into mandatory31/30 fields, or replace existing constructor/mandatory/source/inverse controls. Existing N/4N/drop/history phases retain original boundaries. The installation/provenance inverse must show all of these diagnostic functions absent from ordinary source and that deciding RSS/timing children do not call them.

In the private installed rdocx-py document.rs add exactly one module function `_memory_bundled_font_sources(documents: tuple) -> str`, implemented with exact Rust signature `pub(crate) fn memory_bundled_font_sources(py: Python<'_>, documents: &Bound<'_, PyTuple>) -> PyResult<String>`. Its Rust function name is `memory_bundled_font_sources`, registered by ONE actual wrap_pyfunction addition beside existing Source16 lib.rs138-139 registrations. Extract PyRef<PyDocument> loans for each tuple item, keep those real guards alive, build only transient Vec<&Document> loans to their actual inner fields, and call the Native aggregate with an empty held_outputs slice because Python exposes no raw WordLayoutResult owner. Map Native errors through actual rdocx_to_pyerr. Returned JSON contains only owned diagnostics. No PyDocument clone, from_document, detached product callback, borrowed reference escape or extra Python policy state is selected. Invalid tuple type/member is a real PyO3 setup failure before aggregate, preserved by the external actual child receipt. Even the empty tuple still observes process globals without any Document construction. Existing private Native lifecycle/mandatory Python helpers remain unchanged.

Standalone and PPT font companions bind the already resolved Native fact BEFORE any font demand and use the SAME lower function with their actual borrowed FontManager and actual current output font slice where one exists. Their host diagnostic serializes the same concrete records with its own real root labels. No reciprocal production dependency, installed-PPT omission claim or fabricated Native Document owner is needed. Native/installed endpoint evidence is still required independently of lower inline tests. Output JSON is outside deciding intervals and cannot be retained as a hidden product cache.

### Finite additional observation controls and pending costs

Use existing lower font/bundled-font, Native memory and installed Python carriers only. The finite additional distinctions are: bound no-demand/caller-only state with root/event zero, one selected ordinal then repeated selection with identical actual backing and no extra slot completion, public all32/AsRef demand and real32 slot states, actual metadata clone/manager memory_face_data/LoadedFont/output edge joins without observer Arc-count changes, omitted histories keeping new-root events zero while old eager and retained operation-owned output remain visible, original NORMAL snapshot counted separately without rediscovery, missing/rebound fact setup failure and counter overflow invalidity, genuine lower-to-Native-to-installed JSON equivalence on the SAME current process graphs with complete actually supplied roots. Each phase proves mandatory fonts/output/errors before memory assertions. No previous failure or source-derived unexecuted claim is upgraded into a control outcome.

Record actual inline/counter/row/Vec capacities and real edge counts. Arc<[u8]> payload request, wrapper Arc allocator header/padding, fontdb SlotMap/default-string backing, transitive parser allocations, opaque system/file mappings and allocator arena/RSS effects are expressly not proved by the observer. The required implementation allocation/custody evidence and final qualified physical RSS/profiling/calibration close those real costs without guessed constants, free None, changed caps, a new workload or an invented universal physical theorem. Existing original25 subjects/modes/numericals and all mandatory Source/Field/resource/history gates remain exact.

## Exact Word feature candidate

Propose additive default-on Native features `render` and `html-import`. Current native default system-fonts stays on. Proposed Word default becomes `[system-fonts,render,html-import]`. No customer argument/environment switch or new module is introduced.

For the smallest faithful backend boundary, `render=[]` gates ONLY the29 named current PDF/PNG/raster/save methods listed in FEATURE_SURFACE.json. Keep existing oxml-pdf dependency, lib.rs131 reexports and Pdf/Raster error variants unchanged. The actual annotate_undrawable_images at document.rs55075-55095 calls oxml_pdf::classify_image_draw during ordinary layout, including non-PDF paths. Removing that dependency or diagnostic call is not selected. The earlier optional-dependency proposal was incorrect. Feature-level export removal can permit real dead-code/LTO pruning in the reduced WASM artifact, but that is an artifact hypothesis to measure, not a removed Cargo edge or size saving already proved. Keep layout methods, RenderOptions, SVG output, internal layout engines and layout-bearing public types unchanged. They are used beyond PDF/PNG. In particular `field.rs803/2760` uses layout sequence/format helpers, bibliography.rs2616/2679 uses actual label metrics, document.rs50728 resolves sections and EPUB uses layout numbering/style helpers. Do NOT make rdocx-layout/oxml-layout optional based on a PDF name. The SVG-only API remains available without this backend feature. Existing test-only direct oxml-pdf references must be cfg-gated or supplied by the proper existing dev dependency, without treating an all-target/dev graph as the shipped reduced graph.

For import, use the already existing html.rs MODULE as the finite feature boundary, rather than splitting a parser into another file. `html-import` enables the existing scraper and pulldown-cmark dependencies and gates mod html, its existing public import/result/diagnostic reexports and Document::insert_html_fragment37564. The module's12 public methods include HTML/Markdown import AND MHTML read/write. `to_mhtml_with_limits1680` genuinely reparses through from_mhtml_with_limits1711, so its two MHTML writers must remain within this same boundary. Do not keep those writers while removing their real parser/readback. FEATURE_SURFACE names all12 current methods. All body/source/atomicity/resource work remains unchanged when enabled.

Keep rdocx-html mandatory. Document HTML/Markdown exports at51731 onward and EPUB at epub.rs133/2431 use it independently of html.rs. Therefore disabling html-import does not remove to_html/to_html_fragment/to_markdown or their diagnostics, and it does not promise the whole HTML/layout graph disappears. Error::Html/Mhtml variants own only ordinary data and can remain to preserve the public enum where possible. The explicit reduced configuration's absent import module/types are a feature-surface change requiring the exact Root-adopted compatibility/version documentation, not an accidental all-features claim. Standard Native defaults remain unchanged.

## PPT feature candidate and actual consumers

Current rpptx default-template pulls scraper, although the template/new/ODP paths do not need the HTML DOM. Add Native `html-import=[default-template,dep:scraper]`, remove scraper from default-template, and include html-import in rpptx's DEFAULT list. Replace ONLY HTML importer-related default-template cfg in existing html.rs and its3 import type reexports with html-import. Keep default-template on new/ODP/template-owning code. The importer still calls Presentation::new at html.rs1766, so html-import depends on default-template, not an invented template-free importer. Plain text/HTML export helpers outside the importer remain compiled. No new default method disappears, and render stays the existing separate feature.

Bindings and CLIs are named consumers. Word Python/CLI already call the import/backend methods and must request Native render+html-import explicitly because workspace rdocx disables defaults. Their existing system-fonts/digital-signature policy stays unchanged, including musl CLI's system-fonts omission. PPT Python's dependency should explicitly retain default-template+html-import+render+system-fonts+digital-signatures to keep its existing full effective recipe. PPT CLI retains existing render/signature/template feature policy, do not newly remove command arms or enable Native defaults through unrelated unification. All Python methods/stubs, cdylib names and abi3-py39 remain unchanged. Both wheel maturin recipes still use extension-module and their existing normal release profile.

No binding package gains a backend-removal feature which hides existing Python methods. Cargo additive unification may re-enable a feature, absence is asserted only for a separately built exact package/target graph, not a workspace --all-features artifact. Changed Native modules and existing carriers require real no-default/all-features compilation and actual method/type controls at implementation. Lexical inventories alone are not compiled API proof.

## WASM exported surface and artifact identities

FEATURE_SURFACE records exact current SOURCE methods. Ordinary Word exports constructor, fromBytes, addParagraph, addHeading, addBoldParagraph, addTable, getText, paragraphCount, toDocxBytes, toPdf, toHtml, toHtmlFragment, toMarkdown and replacePlaceholder. Default impl is not a second JS export. Ordinary PPT exports constructor, fromBytes, toBytes, slideCount and addSlide. PPT optional render adds toPdf. Preserve generated free/glue functions and TypeScript as actual generated inventories too, they are not guessed by the source list.

Propose Word WASM's own default feature render forwarding to rdocx/render, with the Native dependency default-features=false as today. It need not enable html-import because no existing WASM method imports HTML/Markdown/MHTML or inserts HTML. HTML/Markdown EXPORT remains unconditional from the separate writer. Ordinary exported methods therefore stay identical while unused importer edges can be pruned. Proposed Word reduced recipe uses its own --no-default-features, omits ONLY JS toPdf and its generated TS method, and preserves every other current export. No stub returning an error replaces a missing method. PPT ordinary dependency still selects default-template, not html-import, default API stays its actual current5 methods, and --features render retains its actual existing6th method. PPT already lacks default PDF, so that absence is no new saving.

Keep current ordinary package names/scopes/version identities and default recipes unchanged. Separate reduced artifacts live in an explicitly distinct `rdocx-wasm-core` output directory, with an explicit variant-labelled archive/source/feature manifest. They are opt-in LOCAL artifact candidates, not a second silently published package at the existing name/version. Standard distribution/npm publication remains held until Root adopts the exact package identity/version/export contract and actual generated TS/runtime inventory. A later published reduced variant must receive a distinct package identity or separately versioned documented contract, not overwrite an ordinary default package. No new release/tag/publish authorization follows.

Actual ordinary CI uses wasm-pack0.15.0, wasm-opt125, Node24.11.1, target bundler and --release at ci.yml560-593. Keep those identified tools for comparison and record their actual selected versions/bytes, not the separate Node24.16 host decoder observation as proof of ordinary CI. The manifests' wasm-opt flags are already `-Oz --enable-bulk-memory --enable-nontrapping-float-to-int`. Do not claim adding them is new work.

## Exact profile and allocator proposals

Propose workspace custom profile release-cli inheriting release, changing ONLY panic to abort. Existing release opt3/fatLTO/oneCGU/strip symbols remains. Select it ONLY with `cargo build --locked --profile release-cli --package rdocx-cli --target <exact-target>` or the corresponding rpptx-cli package. Preserve musl --no-default-features and every actual package/default feature argument. Output paths are target/<target>/release-cli/<binary>, not the old release path. No workspace build, wheel, cdylib, WASM or Native library recipe silently substitutes this profile. Tests use their normal unwind-capable harness, not an invented abort test binary.

The current CLI main functions already spawn the owned large-stack worker and join at rdocx-cli/main.rs715 or rpptx-cli/main.rs528. panic=abort deliberately changes actual CLI internal panic process behavior, normal Result/user-error handling and atomic outputs must remain. This is the user-approved CLI-only direction, requiring actual command/error/panic subprocess receipts before release recipe adoption. It is not hash-neutrality proof or an assertion that panics were observed. Python/PyO3 cdylibs retain ordinary unwind and current detached/attached phases. No global [profile.release] panic change or RUSTFLAGS leak is selected.

Propose workspace custom profile wasm-size inheriting release, changing ONLY opt-level to s. Keep LTO/CGU/strip inherited and do not add a new panic/target-feature/allocator policy. The exact raw Cargo candidate is `cargo build --locked --profile wasm-size --target wasm32-unknown-unknown --package rdocx-wasm` with that variant's explicit features, and separately rpptx-wasm. Apply the SAME pinned wasm-bindgen generation and wasm-opt125 flags to this produced raw binary, do not assume wasm-pack's --profiling flag selects a named custom Cargo profile. An exact supported producer invocation for custom-profile JS glue must be source/tool-help verified at implementation before execution. Preserve ordinary wasm-pack --release as the comparison. Record both raw and optimized bytes, generated APIs and full output. Adopt size tuning only after paired size AND rendering/startup acceptance, not as the new default now.

For musl allocator experiment add an explicit default-off CLI-only feature `musl-mimalloc` forwarding to each CLI's optional target-specific mimalloc dependency. The global allocator declaration belongs ONLY in those two existing main.rs files under cfg(all(target_os="linux",target_env="musl",feature="musl-mimalloc")). Other targets/features use the exact old global allocator. Never declare it in a library/cdylib or infer wheel allocator support from a target. Compare otherwise identical musl CLI release-cli artifacts with/without that feature, keeping actual C toolchain/target, dependency/build-script inputs and error/panic behavior pinned.

Mimalloc is NOT in current Cargo.lock and no source for it was present in the local registry. After Root requested primary evidence, read the official wrapper release commit `abcd2be6171e89190f8087fcaccf001d8bd5bc96`, not a guessed latest version. Propose exact wrapper `mimalloc = {version="=0.1.52", optional=true, default-features=false}` in each CLI's musl target dependency table and lock its actual sys dependency to0.1.49 before any build. The upstream Cargo source lists no default wrapper features and a sys0.1.49-compatible edge. Keep secure/override/debug/local_dynamic_tls/extended/v2 OFF in this initial experiment. [Pinned wrapper manifest](https://raw.githubusercontent.com/purpleprotocol/mimalloc_rust/abcd2be6171e89190f8087fcaccf001d8bd5bc96/Cargo.toml).

The real public type is `mimalloc::MiMalloc`, implementing GlobalAlloc through aligned allocate/zero/reallocate and free functions. The proposed gated global static therefore uses that actual type in the two CLI bins. It does not request C malloc symbol override, enable new FFI policy or claim allocations inside unrelated C libraries use this Rust allocator. [Pinned wrapper API](https://raw.githubusercontent.com/purpleprotocol/mimalloc_rust/abcd2be6171e89190f8087fcaccf001d8bd5bc96/src/lib.rs).

The actual sys source uses cc1.2, a static C build and a v2/v3 branch. With v2 absent it selects the v3 source directory. Its manifest is MIT/edition2018 and declares no rust-version. Neither absence proves Rust1.93 compatibility nor edition2018 implies an MSRV. Preserve actual MSRV/C compiler checks before adoption. [Pinned sys manifest](https://raw.githubusercontent.com/purpleprotocol/mimalloc_rust/abcd2be6171e89190f8087fcaccf001d8bd5bc96/libmimalloc-sys/Cargo.toml).

The build reads actual Cargo target/debug features and C compiler selection, sets initial-exec TLS on Unix when local_dynamic_tls is absent and disables its internal debug mode for a normal release build. These are real producer inputs, not portable allocator-size claims. Freeze C toolchain/cc transitive dependencies, environment, complete packaged v3 C sources and lock archive checksums after real acquisition. None was acquired into the workspace or built here. Official-source inspection is not crate archive authentication or musl success. [Pinned build script](https://raw.githubusercontent.com/purpleprotocol/mimalloc_rust/abcd2be6171e89190f8087fcaccf001d8bd5bc96/libmimalloc-sys/build.rs).

This closes a precise experiment candidate/version/API/feature scope, not dependency adoption. Keep ordinary allocator selected until its actual source archive/lock/build/MSRV/output/memory gates pass. No extra user choice or budget is needed. The selected experiment can be rejected by actual evidence. Existing wheels and all nonmusl targets remain untouched.

## Dependency and PGO decision protocol

Retain ICU auto+compiled_data until exact effective line opportunities and outputs are proven. The source-reviewed raw Japanese auto versus LSTM vectors differ. Current font.rs4143 admits only interior adjacent-ComplexContext ICU breaks, unions UAX14 and applies multilingual_break_allowed. Consequently raw inequality is not product failure and filtered equality is not proven by deleting CJ data. Future same-byte local controls must cover Thai/Lao/Khmer/Myanmar, adjacent SA/CJK/Latin, punctuation, combining/surrogates and wrapper/protected split boundaries, then actual layout/render bytes. A source-pinned positive could select LSTM, an actual mismatch retains auto. No final observed vector is supplied now.

Current flate2 constraint^0.8.5 admits miniz0.8.9 and excludes0.9.1, including the actual WASM edge. No patch may force0.9 into it. Initial F308 fixed assets retain0.9.1 and both locked versions. Compatible direct-edge0.8.9 is a separate candidate, not selected unification. Inventory every actual direct consumer: PDF stream compression, PNG inflate, PPT PDF with_limit and PNG validation, existing test helpers, F305's future ordinary compression and the proposed fixed-font decoder. Before adoption, bind API/feature/cfg and verify exact old/new bytes/errors and32 fixed-font predicates on relevant actual targets. The existing0.9.1 host/WASM results remain0.9.1. If this candidate changes required output or fails the proof, retain both versions and record the genuine refutation instead of forcing compatibility or changing comparator/baselines. Dependency savings are then zero, while the other stage's actual gains must stand independently.

PGO is a FINAL study after composed source is fixed, not a hidden default. Predeclare disjoint training/held-out manifests from existing qualified operation/font/render corpora and original orders, no new customer subject/threshold. Build an instrumented standalone CLI variant using exact profile/target with `-Cprofile-generate=<fresh-owned-dir>`, run only the admitted training corpus, merge actual .profraw with matching LLVM profdata, then build use-profile variant with `-Cprofile-use=<actual-merged-file>`. Pin all source/resources/tool/feature/profile flags and actual profiles/inputs/outputs/PIDs/exits before interpretation. LLVM tool availability/version and command support remain actual producer prerequisites, not invented successful tools. Keep ordinary uninstrumented artifacts and held-out measurements separate. Do not report training elapsed, stale target size or private diagnostic binary as ordinary evidence. Source change after training invalidates applicability and must be explicitly reconciled. Adoption requires the original held-out output/numerical/size/memory criteria, and a negative result is preserved without forcing profile use.

## Finite local and final evidence roster

Existing bundled_fonts/font, Native/CLI/Python/WASM integration carriers provide the local scope, no new binary/module. Require32 exact decoded bytes and metadata/all-field/source-index joins before real decode/allocation work predicates. Distinguish first face, repeated face, all32 public API, caller-only/no-registry, normal/deterministic, cloned manager, overlays and Debug's actual demand. Wrong ordinal returns before registry creation. Meaningful old eager-all construction versus admitted lazy selected-byte work is a genuine different discriminator, not an allocation entry marker. Old private invalid/compile/link failures remain failures.

Default feature controls must exercise Word PDF/PNG/layout/SVG/HTML/Markdown/EPUB/import/MHTML, PPT new/default-template/HTML/ODP/render and exact Native reduced absence. Same-input default Native/Python/CLI outputs/errors stay exact. A feature compile failure is setup failure, not semantic RED. WASM source methods, generated TS and actual runtime properties/exports are compared for ordinary Word, reduced Word, ordinary PPT and optional-render PPT. No --all-features run proves absence. Default no-export-removal is a hard gate.

Profiles/allocator/dependency studies identify exact successful current producers and full bundled assets/build scripts/config before packaged-size or elapsed/RSS interpretation. Font asset package include must add the actual32 encoded suffix files while retaining all original TTF/legal/subset source. Current include only matches ttf/license/notice/subset, so no automatic inclusion is assumed. The old deterministic9,686,196-byte package model is not the current Cargo archive. Actual current crate archive, wheel payload/RECORD/source/native identity, both CLI archives, raw/optimized WASM, licenses/MSRV/API/typing/no-default/hash49/pixel7/native font/render/SDK/package/Source/resource and all F286 histories/calibration remain.

This packet closes finite candidate names, exact crate-private lazy registration/selection and Native-derived omission transport, method/feature boundaries, current consumers and explicit recipe scope. It deliberately leaves actual shipping fixed-asset promotion, allocator actual archive/lock/MSRV/producer admission, custom-profile wasm glue producer verification, exact LSTM/miniz candidate outcomes, F286 endpoint/charge composition and final artifact/numerical observations pending. Those are named technical/evidence gates. It does not silently declare whole F308 approved, replace the original A1-A6, claim a provider, add a formal edge or waive a failed result. Root alone may adopt the proposed canonical reconciliation and authorize implementation/experiments.


### Explicit compatibility, release and completion boundary

Default Native, Python and WASM APIs remain their actual existing full surface.
New default-on Native render/html-import gating intentionally changes the
no-default Native surface and needs the same documented source-break minor
boundary already selected for F298/F301: at least stable-family0.18.0 and
incubating-family0.16.0 as applicable. Minimum Rust1.93 remains. The local
reduced Word WASM variant omits only toPdf and has explicit variant custody.
No default npm identity is overwritten, no second package is silently published
and any later reduced publication needs distinct identity or a separately
versioned documented contract under the existing release holds.

All A308-1 through A308-6, exact three crate-private source bridges, actual
private-only observation/binding APIs, ordinary defaults and finite experiment
fallbacks are selected. Font compression promotion requires all32 exact bytes,
metadata and relevant actual target/config proofs. A failed promotion retains
the original eager provider, not a changed error or font. LSTM, direct miniz
unification, musl allocator, wasm-size and PGO remain evidence-conditioned
candidates, with genuine negative/unavailable evidence recorded and ordinary
choices retained until their reviewed gates pass. No guessed speed/size
percentage or fabricated successful producer is supplied by approval.

HLD03/08/10/12/15, licenses, strict Native/public/installed/typing/WASM/package,
all49 hashes/seven pixels and complete F286 ordinary/private/omission/history/
calibration/RSS and consolidated numerical gates remain the final worklist.
No new formal edge or F308 LOCAL provider gate is added. Actual implementation,
meaningful source/work controls and an independent implementation microscope
still precede integration. No publication, release tag or final approval follows.

## INT clarification, private overlay pieces, 2026-11-13

Recorded by the claude INT from independent microscope pass 1 (`~/rdocx-temp-custody-20261112/s961-f308-impl-1/reviews/F-X308-microscope-pass-1.md`, sha256 90b07824, 1 defect, 2 smells, 9 nitpicks). No user decision changes.

The private overlay pieces this plan selects, the bound fact and setter, the state API and records, the counters, the Native JSON aggregate and the PyO3 diagnostic, stay out of ordinary source as the plan requires. Their implementation is owned by the F-X286 private overlay, which already carries the composition amendment "S96.1 F300/F308 BundledFontSources", and lands when F-X286 composes with the integrated F-X308 source. That overlay work also places the retention guard ahead of `REGISTRY.get_or_init` and the bundled base initializer, and provides whatever eager provider the private census needs, inside the overlay only. F-X308's completion records these pieces as pending in the F-X286 overlay, not as delivered.

## INT clarification, rpptx default-template test binary, 2026-11-13

Recorded by the claude INT from the microscope pass 1 remediation (`~/rdocx-temp-custody-20261112/s961-f308-impl-1`, runs 120, 121 and 303). No user decision changes. The plan asks that the narrowed feature configurations compile their tests. For rdocx `--no-default-features` that now holds, and the break it found was new with F-X308 and is fixed. For rpptx `--no-default-features --features default-template`, the library tests pass, but the integration test binary already failed to compile at Base with 230 errors from render-only APIs used under `default-template`. F-X308 adds no new error there, and the remaining 229 predate it. Gating those render tests is existing debt outside this story, logged as a finding for later planning. F-X308's own html-import gates in that binary are in place.

## Local provider checkpoint, 2026-11-13

The claude INT approves the scoped local gate as the genuine LOCAL provider gate for the formal consumers F-X325 and F-X328, under the run-sprint dependency-prefix route. It actually passed predecessor RED and fixed GREEN on A308-1 to A308-5, exact decoded equality and refusal for all 32 font assets, the gated no-default and default suites, its mutants including the WASM export guard, strict lint, format and prose, a hash harness with 49 entries and the golden pixel buffers matching, and independent microscope passes 1 and 2 ending at 0 defects and 0 smells. The source is integrated at `e7cc614b`, the squash of the reviewed worker head `5bbaa44f`, and the later F-X301 composition kept its controls passing. The feature split and the reduced rpptx profiles that F-X325 and F-X328 lint and test are in that source. The routed private overlay pieces stay with F-X286, and every final sprint obligation, including archive sizes, WASM size and the README re-record, stays pending. No AS_BUILT or SPRINT_TRACKER entry is written here.
