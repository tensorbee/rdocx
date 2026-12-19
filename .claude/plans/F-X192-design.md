# F-X192, Complete the remaining Word bibliography catalogue

**Status**: draft
**Sprint**: S113
**Size**: L
**Depends on**: F-282

## Recovery and scheduling

The user explicitly carried this unfinished full contract from S95.2 to S96.
The 2026-10-28 reorganization now schedules recovery in S98. S96 is reserved for new contributions. It is not complete and implementation has not started. Reset the design before any later
implementation, reassessing evidence custody, the actual comparator/runtime
observation route and sprint capacity. F-282 remains done. The retained S95.2
recovery analysis establishes neither reconstructed source nor full acceptance.

Preserve the partial registered worker at `/private/tmp/rdocx-f-x192-codex`,
`work/f-x192-codex`, its Git metadata/index, surviving files, progress, numbered
reviews and native evidence unchanged. The four missing original unstaged
carriers are bibliography.rs, document.rs, field.rs and regression_test.rs. The
surviving index entries equal the old committed baseline, not those missing
edits. The exact five whole-feature findings mentioned by old progress are not
reconstructable from the available bounded records. Do not invent their content,
claim them resolved or substitute a clean preparation review for a whole-feature
verdict.

The retained recovery decision is
`/private/tmp/S95.2-F192-recovery-decision-preflight-2.md`. It authorizes no
Git repair. After the S98 recovery design is approved, use the normal serial
`/start-feature F-X192` on canonical `sprint/s98`, without `--claimed`.
Record a fresh actual current-source Base and scoped readiness in the existing
canonical progress carrier. Keep the old worker inactive as history. Do not
rename its branch, reuse its stale claim, create an owner alias or copy old
baseline files over integrated repairs. Authenticated individual fragments may
inform reconstruction only with actual bytes, origin and current applicability.
A fresh whole-feature microscope judges the reconstructed current diff against
this complete contract, without rewriting the unknown old verdict.

### Current evidence custody checkpoint

The17October2026 bounded read-only inventory at
`/private/tmp/S95.2-F192-next-step-1.md` found zero regular files or symlinks in
all nine exact historical comparator/APA evidence roots cited by this plan,
including the six AuthorKind part subdirectories. Recorded manifest and
measurement hashes survive in the historical appendices, but their missing
bodies cannot currently be authenticated. This proves present absence at those
paths only, not the cause or date of loss or absence of every possible copy.
No alternate authoritative copy is identified in the inspected records.

Recover and hash-admit the original immutable packet before reusing those
specific results. If no original copy is available, revise a bounded fresh
provenance/diagnostic route with concrete inputs and operation boundaries before
executing it. Do not replay the old broad comparator grids, infer a portable
backend from prose or silently call reconstructed evidence an old producer.
The historical appendices remain unchanged and the full catalogue gate stays
pending. This custody gap does not create a dependency from navigation onto the
full bibliography catalogue.

## Problem

The current source still limits selected bibliography operands, empty results
and collection sorting in `crates/rdocx/src/bibliography.rs`.
`bibliography_sort_key` still constructs
a lowercased people/year/title tuple, which the retained complete-key native
collision and tie evidence does not establish as Word's general comparator.
`source_bibliography_paragraph` retains localized sparse/contributor
admission limits and the non-APA path admits a narrow one-person ASCII
subset. Citation kinds, modifiers, selection and context also remain incomplete.
These recognized standard branches cannot become unsupported-extension cache
retention.

The existing `full_bibliography_catalogue_matches_pinned_word` in
`crates/rdocx/tests/regression_test.rs` checks one source's metadata.
`update_bibliography_transaction` already
stages the document, invokes physical cache rebuilding and publishes once.
Reconstruct missing consumers inside that mechanism rather than replacing it.

## Consumer map

| Rule | Entry points and outputs | Governed behavior | Stages |
|---|---|---|---|
| Catalogue and grouping | `Document::insert_citation`, `insert_bibliography`, `update_bibliography`, `update_bibliography_with_default_locale` | Existing checked field insertion and bibliography transaction own instructions and selected sources | Author, update, save, ordinary reopen, Word regenerate and reopen |
| Locale, order and numeric assignment | Same update methods, existing field evaluators and physical cache rebuilding | Source, field and caller context determine effective locale. Sorting and numeric assignment must agree across related output | Resolve candidates, render citation and bibliography, persist and compare order |
| Rich content and custody | Existing field cache, layout and display consumers | The bibliography transaction atomically publishes paragraphs, runs and IEEE tables with the physical owner | Same-input update, Word/native rendering and save/reopen |

## Behavior contracts and evidence

Retain the signatures in the existing carriers. In particular, `update_bibliography(&mut self) -> Result<BibliographyUpdateReport>` omits application-default context, while `update_bibliography_with_default_locale(&mut self, locale: u32) -> Result<BibliographyUpdateReport>` supplies that context without persisting it. The intra-catalogue selector and ordering rules require the pinned Word evidence in the test plan. F-282 bounds the current shipping subset. The current host reports Word 16.115.3 build 26112915 and its application bundle contains all twelve styles. Current style hashes and the historical pinned catalogue have separate evidence requirements.

In four generated Harvard Anglia collision probes, Word output the same TA/TB bibliography order when physical sources, citation order and seeded RefOrder were varied individually. The first two Word-saved outputs reopened normally. The static stylesheet key prediction alone does not explain these observations or show that Word used the same internal key. The F-X192 section of `.claude/scratch/S98-generated-native-evidence.zip` contains inputs, style hashes, SDK preflights and the saved outputs. The full comparator, APA runtime and catalogue gates remain pending.

The paired APA person/corporate probe rendered the same `Smith, A. B. (2020)` bibliography prefix for both contributors and different citation text. Its bibliography order reversed with physical source order while citation field order stayed fixed. The native saved bytes are in the F-X192 section of `.claude/scratch/S98-later-native-controls.zip`. This bounds the behavior of that finite APA tie and does not expose the runtime comparator input.

Paired Harvard and APA mixed-script probes retained the same Chinese-before-Cyrillic bibliography sequence in Word after reversing the physical source order. Citation order stayed fixed, so the result alone cannot distinguish a style comparator from citation order. The native saved output and original inputs are in `.claude/scratch/S98-native-rotation-and-apa.zip`.

One bounded dense APA instrument put a shared Book source with two authors, editor, translator and date, edition and volume into the thirteen deferred field-locale selectors. Word 16.115.3 refreshed all thirteen exact field instructions, with twelve distinct text results. Selectors 1109 and 1113 agree on this source. The source LCID remains absent, so the outputs discriminate the field selector under that setup. The Word-authored result reopened on disk. Source, Word result, exact per-region text and rich run properties are in `.claude/scratch/S98-F-X192-native-apa-locales.zip`. These observations cover one Book input only. Source inspection confirms that all thirteen numeric selectors reach locale resolution, but none has an APA grammar arm for this Book input. The grammar, Book formatter and rich-run consumer are the bounded change points. The runtime comparator, multi-source and broader catalogue contracts remain open.

## Dependency readiness

F-282 is done. Recovery of the pinned catalogue and actual Word comparator and APA person context are design blockers.

## Acceptance criteria

| ID | Input | Expected result | Consumers | Evidence |
|---|---|---|---|---|
| A192-1 | Pinned twelve styles, seventeen kinds and 223 documented selectors | Exact complete native text, instructions and rich results, including every remaining dense APA selector | Formatters, physical caches and Word | Full catalogue gate in the test plan |
| A192-2 | Empty and multiple selections, grouped citations, sparse/repeated contributors and modifiers | Exact independent field-specific selection, disambiguation, suppression and locator results | Citation and bibliography updates | Sparse/operands and groups/modifiers gates |
| A192-3 | Non-ASCII, equal-key and same-key/different-source controls, explicit and default locale | Word-equivalent order, stable ties and numeric assignment | Collections, both update entry points and reopened fields | Sort and locale precedence gates |
| A192-4 | Rich IEEE table, unsupported extension and late recognized failure | Correct layout/cache boundary, opaque preservation and atomic refusal for a late recognized failure | Document staging, package, layout and rendered output | Existing local refusal/preservation cases and final rich and rendering gates |

## Test matrix

| Case | States | Wrong implementation rejected |
|---|---|---|
| C192-1 | Dense vs sparse APA, ordinary vs alternate style, personal vs corporate | Borrowing a nearby style/selector or substituting a partial grammar |
| C192-2 | Zero/one/many selections, field and source overrides, caller-default context | Shared ambient default or formatting every source regardless of selection |
| C192-3 | Non-ASCII comparator collision and exact tie, before/after reopen | Lowercase tuple or premature tie-break and independently assigned citation numbers |
| C192-4 | Rich valid owner beside a late refused owner and an opaque extension | Partial publication, flattened run properties or destructive opaque-cache rewrite |

## Spec reference

- `docs/hld/02-scope-and-non-goals.md`, DOCX-049 citations and bibliography capability boundary.
- `docs/hld/03-architecture.md`, What stays put, native bibliography versus physical field/cache ownership, current measured admissions and the common label-font provider.
- `docs/hld/04-opc-and-packaging.md`, The package, qualified source graph, bibliography source transactions and atomic structured cache publication.
- `docs/hld/08-rendering-spec.md`, Word bookmark field pagination and physical field-cache/rich result context, with deterministic script rendering separate from native cache equality.
- `docs/hld/10-bindings-spec.md`, native bibliography source/options/update records and the existing native-only API boundary, with Python/WASM preservation compatibility.
- `docs/hld/12-testing-strategy.md`, The Word corpus, measured bibliography catalogue, exact rich results, interrupted versus completed updates and finite source-qualified projections.
- `docs/hld/14-development-backlog.md`, F-X192 complete catalogue scope, exact dependency and differential gate.

## Approach

### Existing carriers and full contract

Keep existing public native signatures and report types. In particular,
`Document::update_bibliography(&mut self) -> Result<BibliographyUpdateReport>`
and `update_bibliography_with_default_locale(&mut self, locale: u32)` continue
through `update_bibliography_transaction`. Source authoring and formatting stay
in bibliography.rs. Physical field discovery, recursive instruction spans and
structured paragraph/table result replacement stay in field.rs. Tests extend
the existing regression entrypoint. No new module, file, crate, trait, generic,
feature flag or dependency is proposed. No dedicated Python/WASM/CLI API is
implied. A concrete need outside these carriers requires revision before editing.

Retain all twelve pinned installed style editions, all seventeen source kinds
and all223 ordinary locale selectors. Cover the thirteen remaining dense APA
selectors1054,1105,1107,1108,1109,1111,1112,1113,1115,1121,2117,2128 and2145 from
each selector's own completed authority. The historical210 dense admissions do
not prove arbitrary inputs. Finish the eleven other styles, sparse and repeated
properties, personal/corporate/plural contributors, missing author/date and
mixed scripts. Preserve rich runs, paragraph properties and IEEE table geometry.

Complete grouped citations, suppression, locators, prefixes/suffixes, numeric
assignment, disambiguation, multiple-source and empty selections, locale
precedence, actual application default and filtering. Source LCID, field locale,
absent/zero/default and filter selectors remain operationally distinct. Do not
insert ambient or guessed en-US defaults. Unsupported producer extensions retain
complete caches with diagnostics, while unfinished recognized standard owners
abort the whole staged candidate, including earlier successful candidate edits.
Locks, stale owners and protected producer topology retain their own boundaries.

### Recover authority before implementing each missing consumer

Authenticate the existing census and selected completed source/result owners
before using them. The retained census at
`/private/tmp/S90-F282-full-catalogue-oracle-readiness-census-20261009.json`
records223 selectors, seventeen kinds,3791 records per style and1475 file
bindings. It is inventory, not arbitrary-input/comparator acceptance. The
retained appendices below distinguish actual completed native results, ordinary
no-F9 reopen, prepared-only files, interrupted caches and rejected hypotheses.
They remain historical evidence at their own epochs, not freshly reauthenticated
by this revision.

Use existing independently observed output to author the smallest concrete
formatter and discriminating local regressions for each missing branch. Do not
replay the old eighteen-command prepared queue, broad native matrix or font-cache
recovery chain merely because it survived. Reuse applicable actual observations.
Current authored source, actual native update and normal reopened output must
remain independently bound. Comparison projections may join only the already
proved finite equivalent adjacent runs, with raw expectations retained. No
font stripping, generic coalescing or guessed rich properties are authorized.

### Sorting and APA person-key barrier

Before production comparator changes, establish actual style/source-kind key
assembly, comparison operands/context and independent tie authority. Harvard's
retained concatenation-collision controls reject tuple equivalence. Source and
citation order reversals separately constrain stable ties. IEEE encounter-order
numbering retains its own authority. The existing APA formatted person author0
runtime properties and DefaultLCID remain a separate missing provenance input.
Do not infer them from neighboring literals or assume corporate/Case evidence
proves person-key assembly.

Retained complete-key ICU, Core Foundation, generic XSLT and isolated host probes
reject only their measured configurations. They establish no portable comparator,
universal script bucket, native call flags or supported Mac ABI. Stop repeated
locale/flag grids without a concrete authority lead. The remaining lead is the
actual transient SortingString and comparison identity/context, separately from
APA person-formatting runtime properties. Static imports and a successful
isolated call are not those observations.

The smallest viable production route remains independently authored concrete
style/source-kind key assembly plus a demonstrated portable comparison route,
inside the existing bibliography carrier with stable source/citation tie rules.
No backend is selected by this draft. No proprietary stylesheet execution,
signed-bundle modification, process attachment or diagnostic installation is
authorized here. A needed native diagnostic must first name its concrete safe
route, source/tool/operation bounds and review. A demonstrated new collation
dependency requires explicit approval and a revised plan with exact version,
data/licence, MSRV, WASM, no-default, dependency graph, supply-chain and archive
riders before implementation. Do not ask the user to guess a comparator library.

These are technical execution barriers, not permission to reduce the catalogue.
Other independently proved consumers can be reconstructed without claiming this
barrier resolved. If it prevents the full contract within the estimate, root
must make the normal explicit split/capacity/carry decision, preserving all
remaining criteria. F-283 has no dependency on F-X192 full completion and need
not wait on comparator research, but shared field/regression/HLD writes remain
exclusive and serially integrated.

## Rejected alternatives

- Restore missing implementation from baseline index blobs or copy another worker's surviving files without provenance.
- Invent the five lost findings or call them resolved through a new clean preparation report.
- Alias adjacent locale grammars, substitute modern style editions or skip catalogue rows.
- Read expected caches from a production lookup or execute a producer stylesheet.
- Reclassify recognized unfinished standard consumers as unsupported producer extensions.
- Adopt ASCII/en-US, raw Unicode ordering, a script bucket or an unmeasured backend as Word-equivalent.
- Replace the staged transaction, introduce another formatter framework or expand bindings without a demonstrated contract need.
- Rerun broad historical captures, complete suites or final risk riders per local formatter change.

## Test plan

**Test gate**: differential. `full_bibliography_catalogue_matches_pinned_word`
checks exact source identities, instructions, selection, ordering, readable
text, rich properties and reopened packages across the complete independently
observed catalogue. No catalogue row is skipped, mapped by assumed language
alias or accepted from a cache fallback. All remaining branch and context
controls pass. Unsupported producer extensions still preserve caches and
metadata with diagnostics. Scoped verification, independent zero-finding
review, unchanged or explicitly reviewed harness output and all earned risk
riders are required before completion.

| Timing | Category | Test or existing carrier | Asserts |
|---|---|---|---|
| local scoped | regression | Named missing-consumer cases in existing regression_test.rs, selected only after their exact retained authority is authenticated | Actual current-Base RED for the missing formatter branch and fixed GREEN, exact source identities/rich output, not a prepared wrapper or metadata-only pass |
| local scoped | regression | `one_unfinished_bibliography_owner_preserves_every_owner` and existing source/refusal controls | Reuse applicable actual source/owner/cache atomicity observations. Add or rerun only the affected discriminating case when implementation changes that path |
| local scoped | round-trip | `bibliography_mutation_and_repeat_updates_reopen_consistently` and `bibliography_namespace_aliases_preserve_opaque_xml` | Source mutation, repeat update, no-op/stale/late failure, physical ownership and exact opaque XML through ordinary library reopen, scoped to changed paths |
| final sprint | differential | Extend existing `full_bibliography_catalogue_matches_pinned_word` beyond its metadata start contract | Entire twelve-style/seventeen-kind/223-selector inventory, exact independent identities/results/instructions/selection/order/text/rich properties and normal reopened packages, no skipped rows or cache fallback |
| final sprint | differential | `bibliography_sparse_and_repeated_operands_match_word` and `citation_groups_and_modifiers_match_word` in the existing carrier | Missing/repeated names, roles, dates/scripts, grouping/suppression/locators/prefix/suffix/disambiguation and numeric interaction |
| final sprint | differential | `bibliography_sort_discriminators_match_word` and `bibliography_locale_precedence_matches_word` | Demonstrated exact key/context/comparator route, independent source/citation order and ties, source/field/absent/zero/application-default/filter distinctions |
| final sprint | integration | `ieee_bibliography_preserves_table_and_story_geometry` | Labels, grid/cells, rich paragraph context and physical begin/separate/end/cache boundaries |
| final sprint | golden | `bibliography_render_uses_matched_content_and_deterministic_fonts` | Finite matched-content/script controls with pinned fonts/tools and metric/tolerance declared before capture, not broad native font or renderer parity inferred from equal caches |
| final sprint | compatibility/risk union | Actual affected native, installed runtime/strict typing/stub, WASM, publication and preservation checks | Shared native changes retain existing APIs and source behavior. Run each actual suite/configuration once, consuming included local cases rather than adding duplicate complete runs |

The retained native catalogue authority is Microsoft Word for Mac16.113.2
build16.113.26092012 with exact pinned style editions and source/results.
Current Word16.114 observations from S95.11 do not silently replace that oracle.
Authenticate original completed operations and normal reopen. If missing controls
require a different available app/style epoch, first identify the exact edition
and context compatibility evidence and revise qualification explicitly. No fresh
native comparison runs during local implementation merely to repeat a retained
valid result. Final oracle/rider qualification stays pending until the integrated
sprint union and source-bound evidence pass.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md`, DOCX-049 complete versus measured bibliography boundary.
- `docs/hld/03-architecture.md`, What stays put, concrete formatter/field/cache ownership and actual admitted catalogue.
- `docs/hld/04-opc-and-packaging.md`, qualified bibliography source graph, physical caches and atomic candidate publication.
- `docs/hld/08-rendering-spec.md`, field cache/rich paragraph/table context and deterministic script/control rendering.
- `docs/hld/10-bindings-spec.md`, existing native bibliography APIs and actual formatting/context admissions, retaining wrapper preservation boundaries.
- `docs/hld/12-testing-strategy.md`, The Word corpus, complete independently observed catalogue and retained finite rich comparisons.
- `docs/hld/14-development-backlog.md`, F-X192 current full scope and explicit remaining qualification, without completion before evidence.

Update exactly these current-intent sections before source freeze and microscope.
Do not insert historical execution logs into mechanism HLDs. Delivery records
claim actual final observations only after they occur.

## Risk routing

- Parser/serializer: read HLD04 The package and HLD06 preservation/order rules. Final source/field round-trip controls prove namespace-qualified physical owners, schema order and byte-preserved unmodelled branches, including mixed-owner late failure.
- Layout/rich result/script output: read HLD08 field/cache and deterministic rendering contracts. Final matched-content controls use bundled fonts on our side, actual independent native content and a declared supported metric/tolerance. No font asset or shaping algorithm change is proposed. Such a need requires revision before editing.
- External oracle: canonical differential-testing rules, original Word/style/source/result pins, explicit completed update and normal reopen authority. Run the consolidated actual comparisons once, preserving unsupported and failed results honestly.
- Published crate behavior: preserve existing native signatures/structs, with no source break or new wrapper surface proposed. Final genuine `cargo publish -p rdocx --dry-run --locked` uses all required local patches and the existing archive measurement assertions below10MiB. Root consumes it through the sprint's publication union once, without a redundant per-feature packaging run.
- Shared native changes affecting existing bindings: HLD10 compatibility and final actual affected installed runtime/strict typing/stub checks. Final `cargo check --locked --target wasm32-unknown-unknown -p rdocx-wasm -p rpptx-wasm` and workspace tests excluding rdocx-py/rpptx-py run once in the integrated union. No dedicated bibliography bindings are added.
- Crate graph, dependency, bundled assets, feature flags and new constructs: none proposed. A demonstrated need for any new dependency, module/file, trait/generic or flag requires the exact normal approval and earned graph/MSRV/data/licence/WASM/no-default/supply-chain/publication riders before implementation. Do not infer that approval from this draft.

## Hash harness

Expected unchanged for the existing49 hash cases and seven deterministic pixel
cases. These new formatting consumers do not authorize baseline rewriting.
Diagnose any actual output delta. An intentional behavior change needs its own
labelled reviewed commit, declared expected delta and exclusive baseline lease.
The integrated final harness runs once, not per reconstructed consumer.

## Exclusive file claims

- `crates/rdocx/src/bibliography.rs`, existing source/style/formatter/context/update carriers.
- `crates/rdocx/src/field.rs`, existing physical instruction/result/cache publication.
- `crates/rdocx/tests/regression_test.rs`, existing native/regression/oracle entrypoint, no new test binary.
- The exact HLD sections listed above, serialized against F-283/F-284 writers.

Root separately leases compiler/cache, native Word sessions, retained input and
capture/output custody, final archive catalogue and deterministic baselines.
F-283/F-284 overlap field/document/regression and HLD providers. Integrate each
reviewed prefix before another writer uses those shared carriers. This plan
permits no source edits during the design batch.

## Implementation checklist

- [ ] Approve this revised current-source/recovery plan and record the actual fresh canonical Base before normal start.
- [ ] Preserve old worker/index/branch/progress/reviews/evidence, with missing source and lost finding identities explicitly historical.
- [ ] Authenticate census and each selected completed source/native/reopen authority without replaying unaffected evidence.
- [ ] Establish actual independent sort-key/comparison/tie authority and APA person author0 context before production comparator edits.
- [ ] Implement missing dense APA and remaining style/kind/sparse/contributor consumers in the existing carriers with unique actual local RED/GREEN.
- [ ] Complete citation/selection/default/filter contexts and affected rich/IEEE/source-ownership atomicity controls.
- [ ] Revise and obtain required approval before a newly justified dependency/API/module/file or unplanned renderer change.
- [ ] Update exactly the HLD current-intent impact sections before source freeze and obtain a fresh whole-feature zero-defect/zero-smell microscope.
- [ ] Consume actual scoped checks and prepare named pending final obligations without a completion or oracle claim.
- [ ] Complete the entire independent catalogue, reopen/render and compatibility/risk union at integrated final source, with actual receipts and reviewed harness behavior.

## Open questions

No new public API, struct-literal break, dependency, module or file is proposed,
so there is no such approval request to answer by guessing. The fresh canonical
implementation route follows the explicit S95.2 recovery direction. Old source
and finding loss is not being hidden as an answered product question.

Q-S98-02 covers A192-1 through A192-4. The unresolved items are evidence: actual native SortingString and
comparison context, exact APA person author0 runtime provenance, and a supported
source/app/style route for any missing authoritative native controls. Before
selecting a new backend, attaching to a process, modifying an app bundle,
executing a producer stylesheet or adding code outside the approved carriers,
root must present the concrete bounded need/route and its normal approval rather
than silently changing the contract. No such action is selected by this draft.
If exact authority remains unavailable, report that blocker and make the normal
explicit capacity/split/carry decision while retaining the full catalogue.
This draft does not approve approximation or completion with those items open.

## Retained historical evidence

The appendices below are preserved from the earlier plan as historical native
study/provenance classifications. Their recorded epochs, limits and rejected
hypotheses are unchanged. This revision neither reran nor reauthenticated their
artifacts and does not turn them into current source acceptance.

## Bounded native key and tie evidence

Word16.113.2 build16.113.26092012 authenticated ten existing name/title/year
controls and six new four-source Harvard Anglia and APA Sixth controls.
The new controls expose Publisher identity markers outside both installed
sort-key builders. All six explicitly completed F9 and preserve exact bytes
through normal reopen without F9. Their nine field instructions and four
source trees survive, apart from native RefOrder. Immutable input hashes,
complete artifact hashes and installed style hashes are recorded in
/private/tmp/S91-F192-key-tie-study/capture-receipt.json and independently
checked before recording this plan evidence. The read-only study appendix is
.claude/scratch/F-X192-native-key-comparator-study.md.

For both styles, baseline identity order is19,20,17,18. Source reversal yields
20,19,18,17. Citation reversal retains19,20,17,18 despite reversed RefOrder.
These controlled equal-key pairs therefore retain source collection order.
Do not use Tag, Guid or citation encounter order to break their ties. This
result is bounded to the tested Book operands and contexts.

Installed Harvard SortingString at HarvardAnglia2008OfficeOnline.xsl:6608
concatenates contributor representation, Year and Title without delimiters.
The two distinct operand combinations Boundary+A+2020+Collision and
BoundaryA+2+020+Collision produce BoundaryA2020Collision. Their native tie
reverses with source order. This disproves the current independent operand
tuple as a sufficient Harvard key. APA uses its formatted contributor and
source-kind-specific title/year assembly at APASixthEditionOfficeOnline.xsl:5826.
Its tested personal/corporate pair is source-stable, but exact intermediate
formatted-key byte equality was not independently extracted.

The existing17-name controls show style-specific mixed-script order and
suffix-sensitive name-equivalent pairs. They do not license a shared raw
Last-name comparator. Portable comparator parity, nonempty/repeated initials,
all source kinds/locales and remaining dense grammar branches are still
unproved. No dependency or production change is authorized by this finite
study. Preserve the existing exact-evidence implementation barrier.

## Complete-key corporate host discriminator

Four additional native controls vary Harvard/APA and forward/reversed source
collection order while holding citation order fixed. Preserved corporate and
title whitespace makes each style assemble the same complete source-established
keys: ' 王 2020 Same title' and ' Иванов 2020 Same title'. Native Word preserves
the exact leading/trailing U+0020 source operands. All four complete results
place the Chinese-key source before the Cyrillic-key source regardless of
collection reversal. Unique selected entries authenticate source identity.

The full capture receipt is
/private/tmp/S91-F192-complete-key-host-study/capture-receipt.json. Exact raw
source XML, UTF8 keys and assembly facts are complete-key-audit.json in that
same folder. Artifact and installed-style hashes were independently checked.
All four explicit native style/F9 results are byte-identical to their normal
no-F9 reopen/save. All five field instructions and source trees survive,
apart from native RefOrder. Generated controls were saved and closed and the
existing APA6 study restored unchanged.

The earlier Harvard-person Cyrillic-before-Chinese order disappears under
these equal complete-key inputs across styles. Therefore an unconditional
style-specific script bucket is unsupported. Key/context assembly can explain
the prior difference, but this two-key intervention proves neither a strict
comparison sign nor a universal host/backend rule. Complete-key portable
comparator evaluation remains unproved. Retained partial-key ICU failures must
not be misreported as complete-key failures or used to reject a backend that
has not actually received these operands. No production dependency is selected.


## Completed compact APA1054 and1105 authority

Exactly the two existing prepared compact controls were copied, updated
through actual APA Sixth Edition selection and F9/save in Word16.113.2,
then normally reopened and saved without F9. Both whole packages are
byte-identical across normal reopen. Evidence remains outside canonical at
/private/tmp/S91-F-X192-own-dense-completion/study.md, audit-receipt.json,
capture-receipt.json and native-UI-actions.json. Root reverified all24
receipt-bound artifacts. Original immutable inputs, prepared mutable copies
and the existing unrelated study window remain unchanged.

Each completed control retains all18 original instructions and physical
field owners, all17 exact qualified sources apart from native RefOrder,
and uniquely identified entries through exact Title or PatentNumber.
Both citation/entry text sets and entry order match the historical dense
capture. Thai1054 retains all414 rich result runs exactly. Tibetan1105
retains564 runs, exact text/order/boundaries/pPr, but216 complex-script runs
replace Arial Unicode MS with Kailasa across all17 entries. Every other
recorded property matches after this one-name replacement. Do not claim
that compact context caused it or make Kailasa a universal style default.
Use the newly completed rich control as its own authority, preserving the
historical typography distinction. SourceLCID remains absent, separately
from explicit fieldLCID1054/1105 and the UI's English language label.

Saved SHA256 values are624799886a170e40fc12b36be97e86e014f2d4aff44a18d8319363560daf87c1
anddc54ffb47d9046aad001192f925996dd74e7b0b329302a0d00dc11b6f0a14e95,
respectively. This finite completion resolves prepared-only provenance
for these compact controls. It does not retroactively authenticate the
historical recovered dense document's execution, prove arbitrary context
or demonstrate a portable complete-key comparator. Those barriers remain.


## Genuine complete-key ICU counterexample

Bounded complete-key research now measures installed ICU C78.3 against
actual fully assembled corporate SortingString operands. This evidence is
separate from the earlier partial-key3900-option grid. Root authenticated
all five artifacts under /private/tmp/S91-F-X192-complete-key-comparator.
Full source identities, native/reopen hashes, key bytes, runtime/API/header
hashes and resolved locale/options are in measurement-receipt.json,
SHA2561ab6125d27fe5bdb1ce88643491497c2a6dfc4d165bcfed9d007c31bf5ad90b9.

Both installed styles produce exactly the same two full keys in the
corporate controls: " 王 2020 Same title" and " Иванов 2020 Same title".
All four completed Harvard/APA forward/reversed-source controls put the
Chinese source first. ICU en_US resolves valid locale en_US/actual root,
with its recorded default warning. Default Tertiary, targeted Primary and
Identical strengths with normalization enabled each compare the first key
strictly Greater and reverse the native order. Source-stable equal-key
handling cannot explain that strict reversal. This rejects those three
measured configurations of this runtime, not every portable backend or
ICU4X. Do not infer an unmeasured style/script bucket or universal locale rule.

The bounded36 comparisons include five genuine complete Harvard21-source
vectors, three Harvard identity/tie vectors and these four corporate vectors.
There are27 failures and nine tie-vector matches. Complete-key concatenation
collisions and source-stable tie behavior remain separately established.
APA person author0 depends on runtime locale formatting properties, so its
sixteen localized non-Case operands per own control remain explicitly
unproved. Corporate and Case assembly is genuine, not a guessed author key.
No dependency, production comparator, baseline or native recapture follows.
A demonstrated complete formatter/comparator route remains required.

## Exact locale input and same-key author controls

The authenticated installed resource search found no standalone APA locale
packet for1033,1054 or1105. The eight-artifact metadata manifest under
/private/tmp/S91-F-X192-author0-provenance has SHA
ab535351e2591426cf58c38097d7626131d0495fcd83e6e5b2b8a3c4f9444d65.
The exact person-formatting dependency is twelve runtime properties and
DefaultLCID, not only four name-order formats. Installed literal proximity
does not establish their binding. Do not adopt guessed English defaults.
The prepared independent diagnostic style is inert. Installation into the
signed Word application bundle is rejected. No supported current Mac user
discovery route or equivalent diagnostic/native APA packet is established.

Two additional native Harvard controls use Corporate operands that assemble
exactly the earlier person keys, Unicode strings ИвановA2020Same title and
王A2020Same title. Native F9/save places the Cyrillic source first for both
forward and reversed source collections, agreeing with the authentic
21-source person vector. Each complete package is byte identical after
ordinary no-F9 reopening. Raw operands and installed assembly establish key
bytes, not direct observation of a transient SortingString. There is no
author-kind inversion in these exact controls. Earlier whitespace corporate
keys are different complete strings and cannot establish such an inversion.

Root authenticated all47 artifacts under
/private/tmp/S91-F-X192-byte-identical-author-kind. Its final manifest SHA is
35219161dd1c712e2fc14748a5e6bf5ee6a6e39b3065f90524b23add84b33ec8.
The installed Word pin remains16.113.2 build16.113.26092012. No production
comparator, dependency or script ordering follows from these observations.

Root also tested the installed public Core Foundation comparison API against
the twelve retained complete-key vectors. Plain, localized, case-insensitive
localized and nonliteral case-insensitive localized comparisons under en_US,
en_GB and the actual en_GB host locale each match only three tie vectors out
of twelve. The144 measurements retain36 matches and108 differences under
/private/tmp/S91-F-X192-corefoundation-probe. This is a read-only candidate
rejection, not a portable backend or a production dependency. APA person
keys remain outside the complete-key comparator measurements.

## Further bounded complete-key comparator probes

Independently authored generic XSLT1.0 sorting with installed libxslt1.1.35
was measured against fourteen retained complete-key vectors. Omitted lang,
en-US and en-GB each match only five of fourteen, across forty-two actual
exit0 invocations. Installed Harvard and APA sort nodes omit lang. FieldLCID
alone does not establish the host comparison locale. Two additional ICU78.3
en_GB hypotheses, explicit lower-first Tertiary and Shifted Quaternary, also
match only five of fourteen. Resolved locale and warning facts are retained.

Root authenticated all twenty-three retained artifacts under
`/private/tmp/S91-F-X192-portable-full-key-followup`. Generic probe source is
independently authored. No proprietary stylesheet was copied or executed.
The five matches are three tie vectors and two same-key author controls.
All five twenty-one-source and four whitespace corporate vectors still fail.
These reject only the measured settings and runtimes. They do not prove a
portable comparator or rule out unmeasured backends. APA person-key runtime
properties remain a separate evidence barrier. Continue independent stories
while identifying exact collation authority or a demonstrated candidate.

## Host comparison authority and bounded diagnostic

Read-in-place current Word load metadata links MSXML. Its imports identify
CompareStringW, GetThreadLocale and GetLocaleInfoW from WLMKernel. Microsoft
MS-XSLT2.2.11 C0016 identifies Windows MSXML sorting through NLS. This is a
concrete authority lead, not proof of Mac bibliography call arguments or
Mac and Windows equivalence. No binary or producer stylesheet was copied.

Root selected an isolated flags0 comparison diagnostic using the documented
Windows signature as an explicitly unproved Mac ABI hypothesis. The actual
child exited0 within its twenty-second timeout in the default sandbox. All
694 calls returned1,2 or3. Contextual LCIDs1033 and2057 each match only five
of fourteen complete native vectors. The same three ties and two same-key
author controls match, while five person and four whitespace corporate
vectors differ. Source keys, UTF16 units, identities and every return remain
in `/private/tmp/S91-F-X192-host-comparison-authority/host-measurement.json`,
SHA256d7ea8117a025fa05270ebbc52f43cf5950f7d15fe487f11f6fadd65024535a70.

Actual bibliography LCID, flags, preprocessing and transient sort keys remain
unobserved. Successful isolated execution does not establish a supported
Mac ABI. No production comparator, dependency or signed-bundle change follows.
Further probes need concrete sorting-call authority rather than guessed
flag or locale sweeps. Exact APA person-key assembly remains separately open.

## Bounded full-key encoding discriminator

Independently authored unsigned UTF16-unit and signed UTF8-byte ordering
each matched five of fourteen complete native vectors. Actual subprocess
exit0, twenty-second timeout unused, exact input bytes and all twenty-eight
measurements are authenticated at
`/private/tmp/S91-F-X192-encoding-discriminator/invocation-receipt.json`.
Both fixed representations order Cyrillic before Chinese in both contexts,
while the genuine whitespace corporate controls reverse that native order.
This rejects those two simple encoding shortcuts only. It does not identify
actual runtime preprocessing or a portable collation algorithm.

The missing authority remains transient actual SortingString bytes bound to
the native comparison identity, locale/flags, lengths and returns, separately
from exact APA person author0 provenance. Static imports and isolated host
probes do not establish those bibliography call parameters. No producer
stylesheet execution, native process attachment, signed-bundle modification
or speculative dependency is selected by this diagnostic.

## Bounded static comparison branch follow-up

Root authenticated the pinned WLMKernel SHA, selected4654-byte static
CompareStringW range and isolated LCID127 flags0 probe artifacts under
`/private/tmp/S91-F-X192-comparison-abi-static`. The corrected static read and
twenty-second child each exited0. Fourteen exact complete-key vectors still
yield only five native-order matches. Earlier failed reader options and
retired expanded output retain their actual receipts. No binary was copied,
producer stylesheet executed, native process attached or application changed.

Static provider dispatch, UTF16 loads and an invariant-locale branch do not
identify the actual bibliography call, provider, flags or transient operands.
This is another bounded rejection, with no production comparator selection.
Exact APA person runtime properties remain a separate completion barrier.
The documented custom-style route is Windows-specific and does not establish
Mac discovery or an arbitrary style-path setter. No custom style is installed.
Further work needs concrete native authority instead of repeated locale grids.

## Current Mac native member capability, 2026-10-10

A bounded read-only Word UI check found both Bibliography.BibliographyStyle
and Options.BibliographyStyle in the installed Object Browser. The property
signature is String. Two Immediate Window getters returned the displayed
Harvard Anglia style name while the existing APA6-year-varied study remained
open. No setter, stylesheet installation or execution, document save/edit,
macro injection or security change occurred. The agent observed an incidental
SaveEncoding panel change, so whole-application state equality is not claimed.

The3349-byte capability receipt is retained in the existing diagnostic
directory. Root authenticated its input design, input receipt and all four
original file identities. Getter values are native UI observations retained
in the tool transcript, not an independent observation of APA transform
parameters. This establishes actual installed getter support, not absolute
path loading, style discovery, Locals equality, original comparator arguments
or F-X192 acceptance. The inert independently authored diagnostic remains
unexecuted. Any next qualification needs a concrete bounded reversible route
and its own review before execution.
