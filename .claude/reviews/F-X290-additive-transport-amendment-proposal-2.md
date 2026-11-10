# F-X290 additive pair-permission amendment proposal, revision2

Status: source-only successor after Root contract pass1 D1. Original proposal and review remain unchanged. This revision requires actual affected independent review and Root adoption. This is incremental input to the existing canonical F290 plan, not a second design plan. No API, production rule, scope change or implementation lease is approved. The canonical initial fact-only scope and all original final acceptance remain operative until Root adopts a precise amendment.

## Proposed finite stage and unchanged completion boundary

Propose a first production stage confined to transparent document permission for a conservatively admitted ordinary horizontal GPOS pair-kerning request. It transports a known decision through existing Word layout/shaping owners and preserves the exact old route for uncertainty. It does not implement all enableOpenTypeFeatures functionality, repair superscript geometry, select a body-line metric law, change nominal run properties or complete F290.

The five original K1 sources remain required, including both off controls, inherited/direct positives and superscript. The exact saved-line label3 bottom0.511225pt failure remains against0.5pt. A successful permission submechanism can discharge only its attributable pair-policy and lifecycle observations. A287 or frame evidence cannot replace these F290 observations. Full F290 completion remains blocked on the original superscript size/rise, saved-line body/label baseline and all original final gates. Historical50 equivalence remains independently missing/carried under F289.

This is a technically bounded stage that Root may review without pretending the whole production repair is closed. No superscript/body-baseline algorithm is proposed. Their unknown laws are factual blockers for later corrective work, not questions for the user to answer.

## Current source authority

Native owns actual settings and staged set/remove at `crates/rdocx/src/document.rs:46374`, `:46382` and `:46397`. Its existing layout-input preparation at `:52051` already reads the Microsoft-URI mode for separate tab/table/note policies. It must keep those policies unchanged.

The nominal inherited/direct run threshold remains `crates/rdocx-layout/src/style_resolver.rs:723`. The physical font and initialized request are available in the existing shaping owners at `crates/oxml-layout/src/font.rs:3365` and `:3445`. The current boolean is an ordinary kern feature override, not a choice of a legacy-only backend. Engine owns retained layout state at `crates/rdocx-layout/src/engine.rs:3077`, and the existing complete result assembler accepts a configured engine at `crates/rdocx-layout/src/lib.rs:652`.

The retained primary MS-DOCX switch/type and mode facts are in `.claude/scratch/S96.1-design-inputs/shaping-primary/PRIMARY_SOURCES.json`. They pin exact Microsoft URI, switch lexical values true/false/0/1 and default mode12. The clauses do not themselves specify the observed mode15 implicit switch precedence. Actual Word16.114.4 Carlito observations in `rendering/native-fact-successor-1/REPORT.md` supply the bounded legacy+explicit1, modern15+explicitfalse, mode14-absent and retained mode15-absent facts. Do not describe this as a universal Word feature law.

## Exact candidate surface

All following signatures are proposed additions or explicit visibility promotions in existing files. They are not current methods except for the two named promotions. No new type, trait, generic, module, file, crate, dependency or feature is needed. LayoutInput and all existing public signatures stay unchanged.

```rust
// oxml-layout FontManager, format-neutral configuration
pub fn set_optional_gpos_pair_kerning_permission(
    &mut self,
    permission: Option<bool>,
) -> bool
pub fn optional_gpos_pair_kerning_permission(&self) -> Option<bool>

// rdocx-layout Engine, Word producer configuration
pub fn set_word_open_type_pair_permission(&mut self, permission: Option<bool>)
pub fn take_if_compatible_with_word_pair_permission(
    source: &mut Option<Self>,
    input: &LayoutInput,
    caller_font_aliases: &[(String, String)],
    permission: Option<bool>,
) -> Option<Self>

// Existing substantive methods promoted from pub(crate), preferably doc-hidden
pub fn new_with_caller_fonts() -> Self
pub fn measure_content(
    &mut self,
    input: &LayoutInput,
    content: &BodyContent,
    available_width: f64,
    related_story_scope: Option<&str>,
) -> Result<(f64, Vec<Diagnostic>)>
```

The FontManager names deliberately contain no Word, OOXML, compatibilityMode or document setting. They configure only its bounded optional GPOS pair branch for explicit nominal kerning requests. No dependency from oxml-layout to Word crates is introduced. The getter has the actual Engine conditional-transfer consumer today in this proposal. It exposes the sole stored configuration, not a second cache or mirrored provenance owner.

The FontManager setter returns true iff the stored Option value changes. It is infallible, repeated identical configuration returns false and retains work, and changed configuration clears its existing shaping memo before future reads. The getter returns the exact stored value. Store one Option<bool> in FontManager, initialized to None in its shared constructor at `font.rs:1011`, which also covers new/new_deterministic/new_with_fonts and Default. Font-input replacement at `:1225` retains this configuration while preserving its existing font/FontId/memo reset. No font is loaded, selected or replaced by either configuration method.

The Engine setter calls the substantive FontManager setter and, only on a changed value, invalidates all dependent engine retained/pending work described below. It returns unit. Engine does not retain a second policy copy. Existing constructors start unconfigured because their real FontManager starts None. Direct unconfigured Engine and facade callers keep current behavior. A direct caller can explicitly opt into this narrowly documented generic capability through the additive API. No new Native, Python, CLI or WASM argument is exposed.

The conditional transfer checks the donor's actual stored FontManager value against the requested receiver permission before taking anything. It then requires every existing exact input, alias and pending-state guard from `engine.rs:4241`. Mismatch returns None without changing source, receiver, donor configuration, caches or results. Successful take moves the existing Engine. It must not configure a donor merely to test compatibility or take it and clear afterward. Existing transfer methods keep their signatures and compare their existing input/alias facts plus an explicit unconfigured permission request, None. Thus they cannot transfer configured work to a caller that has supplied no matching permission. This is a conservative extension of their documented complete-context promise, not an invented successful transfer after discarded work.

Native's three transfer methods use the new conditional method with their actual resolved receiver permission and existing alias slices. The caller-only constructor promotion retains its exact font universe at `engine.rs:4219`. The measurement promotion retains its full existing body and Result/error semantics at `:4267`. These are real additive public Rust surfaces even when doc-hidden. The proposal avoids a public LayoutInput field and its complete-literal source break. Root must review the six named additions/promotions explicitly. No material user preference is needed to choose a parser or an unknown metric law.

## Candidate settings resolver, with conservative uncertainty

Add one private Native existing-file method, proposed `fn word_open_type_pair_permission(&self) -> Option<bool>`. It reads actual typed compatibility triples without mutating settings, source XML, run properties or Document state. It is infallible and introduces no parse/resource allowance. Existing parser failures occur before a Document exists and retain their error. Missing/foreign/unknown rendering facts are not new XML errors.

Select entries only by exact name and exact URI `http://schemas.microsoft.com/office/word`. The two relevant names are `enableOpenTypeFeatures` and `compatibilityMode`. Foreign URI/name lookalikes are ignored and remain preserved. Unrelated actual compatibility entries do not affect this decision.

For the smallest observed profile domain, admit only absent mode or exactly one canonical value12,14,15. No whitespace trimming, leading sign, alternate numeric spelling or extrapolation to mode11/13/16+ is introduced for this new decision. Such spellings/values remain existing parsed source and yield None here. Existing tab/table/note mode parsing is untouched. Absent mode uses the documented default12.

| Relevant imported state | Proposed permission |
|---|---|
| More than one mode entry, even identical, or one unsupported/invalid mode spelling/value | None, old route. No first/last/any-modern precedence is invented. |
| More than one switch entry, even identical, or one switch not exactly true/false/0/1 | None, old route. No XML coercion or silent deduplication. |
| Admitted mode and exactly one valid switch true or1 | Some(true), explicit permission. |
| Admitted mode and exactly one valid switch false or0 | Some(false), explicit refusal of the eligible optional pair branch. |
| No switch and absent/12/14 mode | Some(false), the bounded documented/default and observed legacy/mode14 decision. |
| No switch and mode15 | Some(true), the retained observed Word16.114.4 profile default, not a quotation from MS-DOCX. |

Evaluate uncertainty in either relevant key before applying the explicit switch. Thus a valid switch does not authorize a new branch in an unsupported/ambiguous mode context. A foreign switch is not a relevant invalid entry. None means unconfigured/uncertain, never the general meaning of absent XML. Some(true) and None can currently yield the same glyph result but remain distinct exact configuration contexts.

Checked set/remove continue the existing Native staged paths and CT_Settings replacement behavior. `settings.rs:1621` replaces and deduplicates only the exact selected name/URI. Removing at `:1645` removes that exact key. A caller may legitimately move from an imported duplicate/unknown None state to one admitted checked value, or back by removal. Rendering never canonicalizes the imported source itself. Existing attribute escaping, namespace, package publication, diagnostics and invalid-input refusal remain unchanged. Rejecting a checked mutation preserves the immediate old Document and held results.

## Bounded physical feature rule

Keep stored/effective RPr and every nominal bool unchanged through ordinary/field/generated/rich producers. Evaluate the proposed physical gate only after the existing actual get_font/face acquisition succeeds and after the real HarfRust buffer has its script/direction/language initialized. For kerning=None, nominal false, stored permission None or Some(true), take today's exact feature-creation route without capability work. For nominal true plus Some(false), replace that request's feature with kern0 only when the whole predicate below is proved. Any uncertainty uses today's nominal true route with no new error.

A proposed private helper in existing font.rs is `fn optional_gpos_pair_request_is_supported(font: &LoadedFont, text: &str, buffer: &harfrust::UnicodeBuffer) -> bool`. It borrows the actual resolved immutable face bytes/index, the exact text pushed into this buffer and the actual initialized request properties. It creates no retained fact/cache or public diagnostic. Its name denotes admission only, not actual Word permission.

The exact text argument is a required caller invariant. At the real ordinary owner `crates/oxml-layout/src/font.rs:3381`, a fresh buffer receives the function's `text` exactly once at `:3382`, then only property guessing occurs before feature construction. The helper must be called there after initialization with that same `text` binding, same borrowed font and same buffer, before shaping or any content mutation. The explicit owner at `:3463` similarly pushes its exact `text` once at `:3464` and then sets script/direction/optional language. It must pass that same binding after those property assignments and before features/shaping. If an upstream small-caps/case or segment operation produced the string, the helper receives that actual rendered/sliced string passed to push_str, not an earlier source/unsplit string. Reflow calls the same real owners with its actual replacement text. No buffer reconstruction, text normalization, unsafe access, debug-format parser or post-shaping glyph inference is permitted.

This equality is established by the two private caller bodies using the identical borrowed argument and a fresh single-push buffer, not by inaccessible HarfRust internals. Public len alone is not an equality proof. Locked HarfRust buffer.rs1836 has an opaque crate-private payload, script1938 is only the selected script, and guess_segment_properties805 stops at the first strong script. Therefore the helper must never infer unmixed input from that script getter. Its direct text check below is an exact supported-subset proof combined with actual buffer and face checks, not a source-text-only guess of backend state. Source review must verify no intervening input mutation and that both real callers pass the exact pushed binding. Future changes to that construction invalidate this source proof and require affected review.

The predicate is the closed conservative subset from retained `gpos-capability-1/REPORT.md`, with the following mandatory boundaries made part of this candidate:

1. Restrict the actual pushed text to a nonempty sequence of ASCII letters A to Z or a to z and U+0020 spaces, with at least one ASCII letter. Check exact bytes with existing standard-library predicates, not a new dependency or a permissive Unicode is_alphabetic classifier. Tabs, line breaks, digits, punctuation, combining marks, joiners, variation selectors and every non-ASCII scalar are outside this initial branch and use the old route. This subset includes the exact original AVATAR To request and excludes Latin-plus-Greek even if selected script/direction/length agree. It is narrower branch eligibility, not a refusal or narrowing of accepted document text. Then independently require the actual initialized buffer to be horizontal LTR, selected script LATIN, language None and actual selected latn default ordinary kern. The source-equality invariant above must hold. Any mismatch/unknown uses the old route. A text-only ASCII check or buffer-script-only check is insufficient. The actual resolved physical face and every complete GPOS/GSUB proof below remain mandatory. No family-name guess participates.
2. Check the actual physical sfnt/table directory and supported complete checked ranges. Missing raw tables differ from malformed present tables. Admit GPOS/GSUB layout1.0 and supported GDEF1.0 metadata only. Exclude raw kern, kerx, morx, mort, trak, variable/feature-variation tables and unsupported versions or reserved/optional fields. The actual unselected variation domain remains on the old route.
3. Enumerate every Script/LangSys/feature and referenced lookup index for GPOS and GSUB with exact indexed access, not a partial successful iterator. Require no required feature, LookupOrder0 and FeatureParams0. Reject GSUB kern/vkrn, invalid indices or failed lazy children from the new branch. Unrelated GSUB payload still executes in the unchanged backend. This gate does not certify or reinterpret every unrelated GSUB program.
4. Require a nonempty ordinary selected GPOS kern lookup set with exclusive feature references. Each kern lookup is PairPos2 or one valid Extension9 format1 directly to PairPos2, flags0 with no filtering state, value1 exactly xAdvance0x0004 and value2 zero. No nested extension, contextual/cursive/mark lookup, device or variation index is admitted for the new branch. All coverage/class/glyph/count/offset and reserved-bit checks must complete.
5. Every other GPOS lookup must be a supported noncontextual SinglePos with finite known non-device values. This proves there is no contextual edge from another feature into the removed kern lookup. GPOS-table presence or direct feature exclusivity alone is insufficient.

Carlito's retained actual Extension9-to-Pair2 and disjoint cpsp shape satisfies the static candidate. Existing mixed Liberation Sans has a real legacy kern table and stays old route. Required features, GSUB kern, AAT, mixed/unknown/variable/malformed domains are excluded, not newly interpreted. The actual backend is HarfRust0.12.0 from Cargo.lock. Retained primary source establishes why kern0 can affect legacy/AAT/required/GSUB behavior outside this subset. Do not replace that proof with a function name or disable kern globally.

Use checked storage extents for the actual xAdvance-only format2 matrices, including checked multiplication and complete bounds. Every two-byte matrix value is an i16, so walking all36,463 values is not required for readability proof. This does not waive complete coverage/class/feature/lookup admission. No new capability bit, global map, font fingerprint cache, new FontId registry, arena or persistence is selected. Retained ShaperData is not permission to hide a capability cache.

## Exact cache, error and ownership invariant

One effective permission is fixed for the lifetime of every shaped result readable from an Engine. A changed value clears FontManager's existing ShapingMemo and makes all dependent Engine paragraph/table/header-footer/restart contexts and pending transactions unavailable before another read. Same-value configuration preserves work. No hash-only identity or permission inferred from source settings without checking the actual engine is allowed.

At Engine, clear paragraph_cache_context, retained and pending paragraph/table/header-footer entries and their byte counts, read-enable/full-context flags and restart_cache. Discard result-local source/field/navigation/numbering/body-fragment/picture-owner scratch that could otherwise be mistaken for the current layout. Preserve cumulative instrumentation counters unless their existing meaning requires otherwise. No source/model/Field/owner identity, resource allowance or input is altered. This is the concrete invalidation worklist from `engine.rs:3077` and constructor initialization at `:4134`, not merely clearing a Document Arc. A successful new layout publishes its real pending products through the existing mechanism.

Document checked mutations already drop completed layouts at `document.rs:27771` while retaining engines. Every Native receiver must therefore resolve its own current permission and configure before engine reuse. Held completed WordLayoutResult/FontData Arcs remain immutable snapshots. Refused checked mutation does not install a new permission. A failed layout may lose reuse opportunities but must not publish partial new Document results or expose old-policy work as new. Atomic transfer refusal leaves both engines unchanged.

An exact policy/font lifetime plus transition clear permits the existing ordinary memo key at `font.rs:2676` to remain unchanged. A hit is a result previously computed under the same fixed policy and immutable physical face. Rich/context shaping and reflow do not all use that memo. They must reach the same physical gate again, and old-policy rich blocks must be invalidated before reuse. Font replacement preserves policy but continues existing complete font-ID/memo reset. Aliases remain resolution context, never permission.

Keep required source preparation, caller width/type/namespace checks, actual font loading, selected-face error and first-cause order before physical capability gating. Capability failure returns old routing, not a new error or panic. Empty-text handling stays as today. No root/object/Field/private equality shortcut, skipped source reader, source credit, budget increase or global policy rewrite is admitted.

## Complete existing caller adoption

Native resolves the private permission on actual current settings at each real producer. It does not store session history or a new Document cache. Keep an ephemeral resolved value for a call, apply it after the same existing input/source preparation, and configure the selected engine before retained work. Completed Document cache hits remain valid only because every checked fact-changing mutation uses existing invalidation.

| Existing current owner | Required route under this candidate |
|---|---|
| `document.rs:27819` normal accepted cache | Retain actual normal Engine, configure, call existing complete reusable facade. |
| `document.rs:27844` deterministic accepted cache | Construct fresh deterministic Engine, configure and call reusable assembler. Retain current fresh deterministic ownership and completed Arc semantics. |
| `document.rs:27893` original/tracked options | Preserve existing option refusal first and actual revision projection. Configure either fresh deterministic or retained normal engine before work. |
| `document.rs:27868` policy routing | Preserve empty-font omission Arc identity and system-feature refusal. It is routing, not another policy owner. |
| `document.rs:51332` caller-only | Use promoted existing caller-only constructor, configure, reuse complete assembler. No bundled/system fallback introduced. |
| `document.rs:51362` and `:51401` bundled/alias retained owners | Configure the selected retained deterministic engine independently of font bytes/aliases before work. |
| `document.rs:51512` additional/system fonts | Fresh normal Engine plus configuration and complete assembler. Keep source font priority/system opt-in. |
| `document.rs:51247` detached measurement | Preserve width/source/type/namespace/exact block/related scope checks through `:51306`, create deterministic Engine, configure, call promoted existing measure method. Do not mutate Document caches. |
| `document.rs:51109`, `:51136`, `:51167` transfers | Use new conditional transfer with actual receiver decision, exact font bytes and aliases. Current donor settings cannot substitute for actual retained engine configuration. |
| `field.rs:3156`, `:3426`, `:13020`, `:16374` | Layout-backed fields/numbering already use real deterministic Document layout. Keep staged update/publication and field source context, no copied formatter or hidden feature path. |

The same FontManager owner supplies ordinary, field replacement, legacy/rich and contextual reflow, plus generated labels/annotation calls. Existing nominal metadata and per-run bools remain intact. Neutral shape_text calls with no override remain unchanged even inside a configured Word engine. Explicit Word per-occurrence requests alone reach the new optional pair branch. Unconfigured FontManager/Engine and all ordinary PPT consumers keep None and current defaults. No rpptx source change is proposed.

Public Python PDF/layout/diagnostic/PNG/SVG methods at `crates/rdocx-py/src/document.rs:14480`, `:14519`, `:14577`, `:14671`, `:16851` and CLI layout/convert/render at `crates/rdocx-cli/src/commands.rs:429`, `:805`, `:2307` inherit Native decisions without new parameters. Actual installed public proof remains required. A new Engine API test alone cannot prove those consumers.

## Observable stage criteria and existing carriers

These proposed local controls are not executions. Append to existing carriers only, preserving old failures and ordinary build/artifact proof. Use predecessor semantic RED only where the successful old operation actually produces the wrong feature/output. Newly added API compilation failure is setup, not semantic RED.

| Stage row | Required observation and different discriminator | Existing carrier |
|---|---|---|
| P1, settings | Exact resolver truth table above, foreign URI ignored, same/conflicting duplicates/invalid/unknown mode stay old route. Checked set/remove deduplicates only its key and serialization preserves all unrelated source. Distinguishes any-true, last-wins, broader on/off and mode>=15 guesses. | Existing settings/document tests and Native document.rs module. |
| P2, physical gate | Actual Carlito Extension9/Pair2 activation for the real pushed ASCII AVATAR To request, versus same-face Latin-plus-Greek AVATAR Τo old route under identical nominal true/permission false. Assert the real initialized buffers' equal selected Latin/LTR/no-language properties and equal9-codepoint lengths, but distinct exact text-subset decisions. The second string contains Greek capital Tau U+03A4. Selected script/length cannot discharge it. Preserve mixed Liberation Sans, required/GSUB-kern/shared-context/device/variable/version/failed-lazy-child old-route controls. Compare actual glyphs/clusters/substitution and pair advances. Preserve unrelated active SinglePos/GSUB. Real positive activation and mixed negative routing must be proved, not inferred from no-difference output or hand-authored buffer properties. | Existing font.rs tests near5337 and existing small-caps/context controls. Both private real shaping owners and actual reflow must pass the exact pushed text. Use cfg(test) observation if needed without production export/cache. Bounded in-memory mutations of existing test data may be specified after adoption, no new external font campaign or binary repository fixture. |
| P3, nominal context | Original five tuple construction, off/threshold tie/direct larger threshold and nominal-before-super decision retained. Same physical feature rule in ordinary/field/rich requests and reflow. Superscript size/rise unchanged by this stage and still failing where originally measured. | Existing engine.rs tests at31719 and33375, style_resolver tests, existing field/reflow and line.rs carriers. |
| P4, lifecycle | Same FontId/text/size/nominal bool with actual checked permission change and removal, warm versus cold/reopen, immutable held results and refusal preserving immediate input. A failed or identical setting update cannot install arbitrary private policy. | Existing Native document.rs font-policy/measurement/cache tests and installed test_core.py. |
| P5, transfer | Equal policy transfers exact retained work. Differing/stale-donor policy refuses without taking or configuring either engine, even if receiver input/aliases match. Existing unconfigured transfer hooks reject configured work. | `transferred_warm_layout_equals_fresh_layout` at document.rs75150 and existing three transfer carriers. |
| P6, route composition | Caller-only, deterministic omission, bundled aliases, actual system opt-in where enabled, original/tracked view, detached related-story measurement, layout-backed fields and actual reflow. Public Native/Python/CLI use same source/font decision, with first errors, exact unrelated members and no hidden setup change. | Existing Native, test_core.py and CLI integration entrypoint. No new test binary/module. |
| P7, old-route boundaries | None/Some(true), nominal false, neutral None override, missing/unknown capability, PPT and existing unconfigured direct Engine/LayoutInput results remain old behavior. No whole model/private Field equality. | Existing font/Engine/neutral/PPT source-controlled regressions. |

Final external comparisons reuse original K1 and retained same-source Word receipts only where producer/font/input identity is applicable. The known native version is16.114.4(26110224), with existing pinned Poppler and physical used-face proof. No new native campaign or favorable retry is authorized by this proposal. Any actually required new producer observation needs its own named contract and ordinary orchestration. Existing final original-source native, schema where applicable, installed/typing/strict API/packages/WASM/hash/sprint union remains once over the integrated result.

## Cost and acceptance debt

Complete metadata admission still has font-table-dependent work on every eligible uncached rich/context request. Avoiding the36,463-cell value loop does not prove low cost. No throughput, allocation, RSS or elapsed improvement is claimed. Actual request count/activation and affected execution cost are stage evidence debt to review before this change receives performance applicability, using existing workload/gate obligations rather than an invented threshold. A cost failure or unclosed parser predicate stops adoption/qualification at that boundary. It does not license a new retained capability cache, skipped checks or changing the fallback.

P1 through P7 can establish a finite permission submechanism after reviewed implementation. They do not close A290-2 superscript geometry, A290-4 saved-line placement or the entire original A1-A7 acceptance. Preserve original K1-0/2 max0.336370, K1-1/3 max3.715936, K1-4 max4.946208 including vertical3.46029 and saved-line bottom0.511225 observations. Expected pair-output changes require a labelled intentional behavior commit with reviewed delta. Existing49 hash/seven pixel controls remain required, with every unexpected delta investigated. F289 missing50 and F288 frames remain separate carries, not waivers.

Do not mark F290 complete, claim native parity, narrow original acceptance or rewrite old failed receipts on this stage. Full production completion remains factually unclosed until the superscript and body-baseline mechanisms obtain their own source-supported amendments and all original gates pass. No new material user question is identified for this bounded technical option.

## Proposed definitive HLD worklist for this stage only

If Root adopts this exact production stage, replace initial HLD None with exactly:

- `docs/hld/03-architecture.md`: actual Word-to-neutral configuration ownership, immutable shaped-work lifetime, exact reuse/transfer and no capability cache.
- `docs/hld/04-opc-and-packaging.md`: typed settings are read without imported XML canonicalization, checked set/remove and refusal/package preservation remain, rendering fallback is not a parser policy.
- `docs/hld/08-rendering-spec.md`: nominal threshold versus document permission, exact conservative settings/request/font domain, unknown old route, no global OpenType/legacy disable and separate unresolved script/baseline laws.
- `docs/hld/10-bindings-spec.md`: exact additive Rust surfaces/defaults, unchanged LayoutInput/Native/Python/CLI signatures and inherited public behavior/error/held guarantees.
- `docs/hld/12-testing-strategy.md`: stage-local facts versus original final failure/gate debt, actual version/font/artifact custody and no historical50 qualification.

No HLD14 status/size/dependency change, no ledger/tracker update, no HLD15/font asset change and no other spec edit is proposed. The final canonical amendment must name these exact scopes before source edits. This file does not apply that amendment.

## Risk and verification routing

The candidate earns layout/shaping, font-table admission, public published Rust API, compatibility/imported-state, cached-read-fact, shared-consumer and performance-impact review. Apply canonical risk-routing mandatory reading, including HLD04/06 for parser work even though no XML parser grammar changes. Preserve checked bounds and no new product errors on uncertain font metadata. No dependency reversal or bundled-font licence/content change occurs.

After actual independent adoption and normal claim, local genuine RED/GREEN, affected all-target checks/strict Clippy, formatting/prose/adapters and microscope apply. Actual public semantic proof must bind current successful ordinary build/config/artifact/install, not metadata alone. Final integrated union includes strict API/typing, packages/size/dry-run, WASM and deterministic hash/pixel/font riders once. No build or execution is authorized by this source-only proposal.

## Affected D1 remediation and proof still due

Root's original contract pass1 found one concrete callable gap. UnicodeBuffer exposes selected properties, not the input sequence, so the former two-argument helper could not enforce mixed-script exclusion. This revision adds the exact pushed text to the private signature and selects an explicit ASCII-letter/space subset that standard-library operations can prove without a new dependency. It does not claim an all-Unicode Latin classifier or weaken the unknown/mixed fallback.

The decisive source-only counterexample is all-Latin AVATAR To versus AVATAR Τo with Greek capital Tau. Both have9Unicode scalar values and begin with Latin. The locked first-strong-script guess can select LATIN/LTR with no language for both. Those are source predictions, not executed buffers or shaped results. Future local controls must construct them through the actual shaping owners, assert the real properties and show positive Carlito activation only on the admitted exact pushed text. Mixed text must retain the exact old nominal kern request and old result. Merely reporting helper false on a fabricated request is insufficient. Also keep subset-negative empty/all-space/non-ASCII or mismatch controls where needed to reject a length/script-only implementation.

All public APIs, exact settings precedence, staged scope, cache/transfer/error rules, caller map, HLD worklist, cost debt and original acceptance from proposal1 remain unchanged. The source-equality proof supplies no new product run, native fact, semantic pass or self-approval. Root must perform the actual affected contract review before adoption. Superscript/body-baseline laws remain unknown.

## Source and evidence pins

Canonical HEAD at packet write: `4a9bfb0c812685ac2010a0a725a7458f8547929c`. End-of-read hashes only, not a build or before/after execution receipt. The earlier readiness report SHA is `a82e266ee1cbc52ca58e7b85b79adb23f18f166199bc277b6a73699b6521473c`.

- `.claude/plans/F-X290-design.md`: `a02698522238392f968299d7d2c688c28d21ac5003ab5dd30c212b340664a364`
- `crates/rdocx/src/document.rs`: `b08fbfb2e3768adf9c1cf8e4a6e5e2911fc5a7226724f5cc9a9a3bf5ed7e3be8`
- `crates/rdocx/src/field.rs`: `3561a61716d261d6bcd6e03f1e63dd8f7b769ecd63a25175a097df254c68f3c4`
- `crates/rdocx-oxml/src/settings.rs`: `6e385650d40d6e96f7ac569465740f28eb72e24d70db3d35914adffa3e45c2f1`
- `crates/rdocx-layout/src/engine.rs`: `0b5a2acb45209989a877a056e69d218c396b57e76fa1233f1daf0ec587c5353c`
- `crates/rdocx-layout/src/input.rs`: `ea59c571f7693b9ddba1c2c22519cbb1f12698557e5881aa692904bb5bce63ee`
- `crates/rdocx-layout/src/lib.rs`: `40584a64fdbb9a44dddb932e02b465e0d4a6aeec5c92300fbc5e12da137ee692`
- `crates/rdocx-layout/src/style_resolver.rs`: `db27eadf7f0f037250c35970a7016e693fecd1b5c378a267e916eebff837a7f5`
- `crates/oxml-layout/src/font.rs`: `ec37e321714d850852c278af262ab0ff2bfe74dca1bd8df30a140690d29a4469`
- `crates/oxml-layout/src/line.rs`: `ee4795ba197620e4fac18033f3e84ae9749c940b06bfeb82eb969232e33289ea`
- `Cargo.lock`: `918faaaf6a2068b6233436eadc23dac2aa68a6d8670f1798b822baf88fda3d5a`
- `.claude/scratch/S96.1-design-inputs/shaping-primary/PRIMARY_SOURCES.json`: `2a5a42e6f02104764b886511bd53a38fe2e8d1c73d861c4878f920e426b67d2c`
- `.claude/scratch/S96.1-design-inputs/shaping-primary/EXACT_SETTINGS_FACTS.json`: `406eb853e6dbbe6bb5e928c8e4e79a01bbbbc2402c5be949bbe7c247fca396a1`
- `rendering/gpos-capability-1/REPORT.md`: `aa9c9cb4cce68c439f952f09524e9fe441aa115cd1713a71370a0bb3956529bf`
- `rendering/gpos-capability-1/SOURCE_PINS.json`: `da4a669d4fa5f5ae077b0e3b4847d5aecac02f798d4d5236d2725390e72fb547`
- `rendering/backend-source-successor-1/REPORT.md`: `2eaee856d9bd6ba7aa88c16709f016e9fce901198f79abac4ef66478d4f1a293`
- `rendering/native-fact-successor-1/REPORT.md`: `d4a67564171d604efab45d6dc5bf15ea06fb63416f36d9da57d6f2449e69619e`
- `rendering/saved-line-static-closure-1/REPORT.md`: `26a6c6bb1d6056ac9768e4f4ddd78225004c4318e87dc59c7cbe873e9d5fa17e`
- `rendering/line-source-terms-1/REPORT.md`: `5c206d05b58ecc30fc4ec9219ff2ce0fcf64b3b358edead6c3bacbd681eff9b8`
- `rendering/transport-contract-preparation-1/REPORT.md`: `b31cf6fb9516c23804a94819ac27e766885cc11d39a62732e1003f229fd34fde`

Revision2 lineage: proposal1 `18ba7c7676c911032cbf217887b08b5b7d707aba2658b51275578725c7253491`, Root contract pass1 `1190fde49daf6b7175b03e186b39a0161ddfb7505c09fd03ea8d4b1c74e088a4`, locked buffer primary source `0cf428118c97ccbf42df304bd029bca258f2e74b0f51f2c11e579f443c85f091`. The original proposal/current FontManager pins remain unchanged. Only the helper surface, exact text/subset proof, decisive P2 control and this remediation disclosure change.
