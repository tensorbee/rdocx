# F-X383, Compare changed text leaves containing XML character references

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

## Problem

`crates/rdocx/src/comparison.rs:14041-14149` obtains the actual checked text model, then permits only one Text event inside the source leaf. quick-xml represents references as GeneralRef events. Consequently a changed ordinary text leaf containing a legal reference can fail the later source-shape check even though the checked model already supplies its decoded scalar text. This is a source-supported gap, not an executed current-source semantic RED.

Q-S961-INT-135 registers ENTITY. Frozen intake MATRIX C08 and Issue453 B12 belong here. PR450's candidate and reported outcomes are unverified on current canonical source. Equivalent resplitting, drawing fields, empty rPr and formatting remain F-X384 through F-X387. This story changes neither Character scalar shape nor F-X291 compaction, F-X294 throughput, F-X287 note policy or strict source authority.

## Spec reference

- `docs/hld/03-architecture.md:1728-1759`, comparison physical source selection, scalar projection and transaction lifetime.
- `docs/hld/04-opc-and-packaging.md:2494-2525`, checked operation Source and preserved owner identity, including mandatory reads and Field/resource effects.
- `docs/hld/10-bindings-spec.md:3290-3338` and `:3514-3572`, comparison destinations, story categories, options and Native/Python/CLI consumers.
- `docs/hld/12-testing-strategy.md:520-534` and `:5071-5085`, comparison regressions, real public consumers and held-state parity.
- `docs/hld/06-presentationml-model.md`, retained unmodelled child and schema-order policy. No presentation implementation changes are proposed.
- `docs/hld/14-development-backlog.md:10364-10379`, the complete F-X383 registration contract.

## Approach

Keep the existing private signature `source_text_fragment(xml: &str, context: &NamespaceBindings, scalars: Range<usize>) -> Result<String>` and its two real caller paths. After the existing `source_content_model(xml, context)?` selects one Text or DeletedText model, replace only the single-Text counter rule with admission of `Event::Text(_) | Event::GeneralRef(_)` at depth one. Remove the now-unused counter. Preserve every other event arm and error boundary. There is no new public API, module, file, trait, framework, decoder, cache or Source read.

The model remains the decoded scalar authority. `CT_R::from_xml_fragment_checked` at `crates/rdocx-oxml/src/text.rs:10263` first performs the existing Word input admission and checked validation. The selected text decoder at `:9346` and `:10389-10423` supplies text. `crates/oxml-core/src/xml.rs:398-425` validates named references and XML 1.0 character references. Do not relax the permissive fallback of unrelated `xml_text::decode_escaped` consumers, or substitute its broader CDATA-capable reader for the current shape gate.

Ranges remain Unicode scalar ranges over `text.text.chars()`, not encoded bytes, UTF-16 units or reference spelling. Reversed and out-of-range bounds retain the existing error after checked parsing and source-shape validation. An otherwise supported reference leaf with invalid bounds will now reach that range error. Decimal, hexadecimal and named spellings for the same value must yield the same selected scalars. Empty and full ranges retain current behavior. Existing output escaping at comparison.rs:14147 prevents a decoded ampersand or less-than sign from becoming markup.

Retain the actual qualified source leaf name, namespace context and shell. Payload spelling may normalize through the existing escape function. Existing `xml:space` handling adds preserve for a newly whitespace-bounded slice. That existing opening rewrite may normalize attribute quoting, so exact opening-byte preservation is asserted only when no such rewrite occurs. Unselected opaque siblings and preserved source payload remain byte-exact. No child reordering, new XML placement or broad supported grammar follows.

CDATA, comments, PI, nested children and other opaque events remain refused when this helper's selected-leaf path reaches them. This does not impose a new global rejection on opaque input that another existing path legally preserves. Checked malformed input still fails before the shape scan. Keep the original public caller ordering of option checks, Source/resource/Field work, candidate preparation, destination proofs and publication.

### Source and intake identity

Inspected product bytes are unchanged from canonical ce323bc7 through the metadata-only checkpoints. Final draft capture HEAD is `f5af05794ab38428ff06170802c088cafab63c6c`, branch `sprint/s96.1`. Other untracked plan/review artifacts were present, so no clean-worktree claim is made. Recheck product and approved contract before claim.

| Input | SHA-256 or immutable identity |
|---|---|
| comparison.rs | 23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3 |
| Native document.rs | 6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87 |
| revision.rs | 7e1d4c0f86426f0f354bdbaf3664fa16905c4153d33a0f6d46d517208b9e731b |
| rdocx-oxml text.rs | 77b779b18603be968129a57f3a2323505a147ac854ee03e5beeb1c2b28c5a20f |
| oxml-core xml.rs | 5e71a6d5b2e2e4e9c3ee833c2c775a64120c16a6188bf94065b70d7c419d85d5 |
| oxml-core xml_text.rs | 66f929b53e5ad801d7bb06e963c52da83a0af76d2bb386c8c514b22f3feb19a3 |
| Python document.rs | e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9 |
| CLI commands.rs | a101c8e349fdb825c3145b60d07e524a8d95b705a9563b6a254fc2cd1cc8fe95 |
| Frozen intake MANIFEST-2.json | 9e142b969797ff458049a31eeaff94e44fdf5ec3145b074e3a440df0a8126f17 |
| PR450 head | d3c5dc4e793273af0879cb3b19e3884e925df657 |
| Verified donor comparison patch | c31ba0d8b8ed0f2b89d1fd35b25423447fa019f467a4203b10ccd035b156bee7 |
| Verified donor regression source | bc6ffc5ae8831d5bdb670259f08d8bb43653a1651882fdaa6d7711a72f4db44a |

The frozen primary material is under `.claude/scratch/S96.1-github-intake-20261117-1/`. Its HANDOVER, addendum, MATRIX, NEW-GAPS, Issue453 body and verified PR450 blobs supply claims, not current execution evidence. Root authenticated that intake separately. The unavailable original Issue453 pair remains pending and must not be represented by a fabricated native artifact.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Select decoded source scalar interval | `source_text_fragment`, called from publication capture at comparison.rs:13519 and `preserve_run_source` at :14231 | Existing checked model, actual scoped source and supplied namespace bindings | Checked model, selected fragment, emitted run |
| Physical publication authority | `run_publication_roles` at :13838, resolved leaf restoration at :13558 and preserved-run publisher | Keep typed/raw slot mapping, selected owner, ordinal, scalar interval and immutable source/context proofs. The helper alone is not an owner certificate | Candidate construction, source-bound publication, save/reopen |
| Native comparison | `Document::compare` and `compare_with_options` at :1128-1138 return `Result<Vec<ComparisonDiagnostic>>` | Existing options and default Run granularity. Word and Character use their existing token/scalar policy | Compare, actual story revisions, both resolution destinations, second compare |
| Native resolution | `Document::accept_all` and `reject_all` at revision.rs:507-512 return `Result<usize>` | Existing resolver and package-wide destination checks | Held/fresh model, save/reopen, resolved content |
| Python comparison | document.rs:15255-15310 `compare(edited, author, timestamp, *, granularity="run", ignore_formatting=False, ignore_whitespace=False, ignore_fields=False, ignore_comments=False, ignored_stories=None)` returns diagnostic tuple | Existing options validation, staged clone, Native call, Conservative preparation, commit/install. No new arguments or return type | Installed import, held handles, compare, `accept_all()` or `reject_all()` integer result, reopen |
| CLI | main.rs:310-354 and commands.rs:1995-2060 `compare original edited --author ... --timestamp ... --granularity word|character` with existing flags, JSON and output path | Open both inputs, Native compare, actual revision count, publish only after success | Exit/output artifact, `revision accept` and `revision reject`, reopen |

No Python or CLI private fragment API is added. Existing omitted defaults, explicit `None` handling for `ignored_stories`, invalid mode/story validation, empty/no-op behavior and error mappings remain unchanged. No numeric conversion, non-finite or Python boolean policy is introduced. Publication retains current live-handle invalidation rules and failure atomicity.

The exact Native signatures remain `compare(&mut self, edited: &Document, author: &str, timestamp: &str) -> Result<Vec<ComparisonDiagnostic>>` and `compare_with_options(&mut self, edited: &Document, author: &str, timestamp: &str, options: &ComparisonOptions) -> Result<Vec<ComparisonDiagnostic>>`. The first delegates to default options. Timestamp and option validation stay before either comparison input is built. `ComparisonOptions` keeps Run as default, Word and Character as explicit granularity, four false ignore flags and an empty ignored-story vector. Python omitted or `None` ignored stories maps to the same empty vector as `[]`. Unknown mode/story and duplicate-story rejection remain at their current respective wrapper/Native boundaries. This story does not add a reset, setter, revision selector or new resolution overload.

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Qualified ordinary text leaf | At depth one permit any ordered Text/GeneralRef sequence already accepted by the checked model. Preserve one selected typed text leaf, actual qualified root and source shell | comparison.rs:14020-14149, checked text.rs:10263 | A383-1 and A383-2 |
| Named and numeric references | All five predefined names, decimal and hexadecimal legal XML 1.0 characters. Astral character is one scalar. Select decoded values and escape once | core xml.rs:398-425, text.rs:9346 | Prefix/suffix/interior/full/empty cuts and encoded-spelling controls |
| Invalid lexical or opaque payload | Unknown entity, malformed numeric reference, illegal zero/surrogate/out-of-range reference, malformed attribute, unbound qualified root, nested child, CDATA, comment and PI keep existing checked-ingress or selected-shape refusal | Existing checked XML/Word path and current shape arms | A383-4 distinguishes open failure from compare failure and never counts a fixture rejected before compare as semantic RED |
| Existing DeletedText/private caller | Same helper behavior where the existing caller actually selects that model. No expansion of admitted revision histories | comparison.rs:14046 and preserve_run_source | Private discriminator plus existing public revision-policy refusals, A383-4 |
| Wrong owner/source | Same bytes or equal decoded text do not authorize another occurrence, role, namespace context, scalar range or source selection | RunSource at :10044, roles at :13838, restoration at :13558 | A383-5 actual publisher controls, not a helper-only surrogate |
| Related physical owners | Existing admitted body, header, footer, footnote, endnote, comment and text-box paths retain their owner/relationship/part boundaries | HLD10 comparison story contract and existing comparison inputs | Bounded fixtures with actual physical part/owner witness, A383-3. Unsupported existing placements remain refused |

## Dependency readiness

Formal dependencies remain none. F-X291 is locally completed and integrated at d0420652b6c8358f61e05c45a8f514fc436d2aa8, with its actual Native/installed-Python/CLI proofs retained. Do not reopen it or claim new work under its F-ID. F-X294 and F-X287 remain in progress with their own qualification debt. Before claim, coordinate the shared comparison/revision carriers and source ownership with those workers and F-X384 through F-X387. A donor stack is not a provider edge. If design or implementation discovers a necessary new mechanism outside this scope, return to INT for a successor or explicit contract amendment before claim or repair.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A383-1 | Qualified Text/GeneralRef sequences, all five names, decimal, hex, astral and alternate prefixes with source attributes | Exact decoded scalar cuts, valid single escaping, retained qualified shell, existing xml:space behavior, both helper callers reached | Private real caller paths | `source_text_fragment_accepts_qualified_reference_sequences` | Integrated parser/preservation union |
| A383-2 | Independently opened original `A&amp;B` and edited `A+B` in an ordinary body run | Fixture admission succeeds first. Existing source reaches the reference shape refusal. Fixed Word and Character produce deletion `&` and insertion `+`, actual revision records and successful public return. Run mode remains its existing control | Native, installed Python, CLI | `comparison_reference_leaf_has_real_public_red_green` and public tests below | Actual RED/GREEN pending |
| A383-3 | Frozen donor complex string `Smith&amp;Sons pay &quot;now&quot;, caf&#233; &#x1F600;` versus plus/later variant, plus bounded related-owner controls | Word retains the literal four-change expectation from donor source only after an actual current fixture proves it. Character keeps existing scalar shape. Changes belong to exact physical owners with no unrelated payload loss | Same public consumers, bounded Native owner fixtures | Same Native carrier, body/header donor reproduction and other owner controls | C08/B12 current outcomes and original Issue453 pair remain pending |
| A383-4 | Malformed references/attributes, illegal characters, CDATA/nesting/comment/PI, reversed/out-of-bounds ranges, simultaneous lexical/shape/range faults | Existing first error and caller order retained. No publication or held-state mutation on failure. Valid reference plus bad range reaches the existing range error | Checked helper and public admitted paths | `reference_leaf_keeps_checked_errors_and_opaque_cuts` | Checked ingress and existing Source/Field suites |
| A383-5 | Equal-text different owner, repeated occurrences, alias/rebound context, wrong selected ordinal/role/source range | Existing strict publication refuses wrong source atomically. Qualified legal reference control succeeds. No equality-only authority | Both publication paths, Native transaction | `reference_leaf_publication_rejects_wrong_source` | Existing strict source suite and integrated graph checks |
| A383-6 | Compare each valid public pair, hold supported preexisting handles, resolve separate copies both ways, save/reopen | Reject gives original destination, accept gives edited destination, protected metadata/relationships/source survive, held/fresh observations obey current rules. Second compare produces zero actual story revisions, not merely zero diagnostics | Native, installed Python, CLI | Native test plus `test_comparison_reference_leaves_preserve_public_destinations`, `compare_reference_leaves_keep_both_destinations` | Installed binding and CLI integrated qualification |
| A383-7 | New edge whitespace, empty/reference-only leaf, escaped `<` and `&`, unchanged pair, relevant ignore options and ignored story | Existing formatting/whitespace/fields/comments/story policy, no-op shape and unselected opaque bytes retained. No Character compaction or default Run behavior change | Native with public option checks | Bounded controls in existing carriers | F-X287 V1/Q28/Q29 and F-X294 unchanged |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Simple body pair, Word/Character plus Run control | Two precise changed scalars for Word/Character, existing Run shape | Passing private helper while public publisher still fails |
| C2 | All named references and decimal/hex equivalent values, one astral value | Same decoded cuts across spellings and scalar boundaries | Encoded-byte or UTF-16 slicing, second decoding |
| C3 | Mixed text/reference sequence and reference-only/empty leaf | Every permitted depth-one event retained and escaped once | Accepting only the first event or dropping an empty result |
| C4 | Complex donor body/header plus finite owner-specific Native fixtures | Correct physical occurrence, Word four-change witness where applicable, same destinations | Flattening related owners, adopting donor success without execution |
| C5 | Opaque/nested events and lexical/shape/range joint faults | Original admission/refusal and first-error boundary | Globally permissive text collector or reordered validation |
| C6 | Wrong-source equal-text occurrence, changed prefix binding and protected siblings | Atomic refusal or exact selected source publication | Byte/text equality as certificate, losing opaque payload |
| C7 | Native/Python/CLI, held/fresh/save/reopen, both resolutions, option/no-op controls | Same literal public destinations and actual revisions | Diagnostic-only success, wrapper staging or output-publication bypass |

This is a bounded risk matrix, not a full product of modes and owners. All-owner source selection is covered in Native fixtures, while installed Python and CLI use the same decisive body/header inputs and real public options to prove wrapper behavior. No new rendering behavior is claimed. Existing final native Word evidence remains required independently of same-consumer round trips.

The finite Native owner schedule is one ordinary body paragraph, one header, one footer, one footnote, one endnote, one comment and one body text-box story, each containing the simple reference change plus a distinct unchanged sentinel outside the selected leaf. Use independently admitted current fixtures for those existing supported stories. Retain exact part names, relationship targets, physical occurrence and qualified raw payload witnesses. Run the full event/spelling/range matrix only at the helper and ordinary body consumer, Word plus both destinations for each related owner, and Character plus installed/CLI checks on body/header. Existing unsupported ingress remains a refusal control, never a reason to force new admission under this story. If a promised fixture cannot be admitted on current Base, preserve that failure and resolve the factual contract with INT before counting acceptance.

## Rejected alternatives

- Decode references in a new helper or globally relax xml_text fallback. The checked model already supplies values, and the broader change would affect unrelated ingress.
- Collect all descendant text or accept CDATA. This erases the current selected-leaf/opaque boundary.
- Normalize all XML or merge Character runs. Neither is needed for the gate defect, and both exceed the story.
- Accept donor tests or an equal string as source authority. Neither proves current public semantics or physical ownership.

## Test plan

The backlog test gate is **regression**. Add tests to existing comparison test module, existing Native integration entrypoint only where actual fixture builders require it, existing Python comparison carrier and `crates/rdocx-cli/tests/integration.rs`. Do not create a new test binary or source file.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local before repair | regression | A383-2 and A383-3 public fixtures | Open and qualification prerequisites pass on actual old source, then selected compare fails at the intended shape gate. Compiler/fixture failures are not semantic RED |
| local after repair | regression | Four named Native tests in A383-1 through A383-5 | Exact source, values, failures, first errors and actual publisher behavior |
| local after repair | binding/CLI | Named Python/CLI tests in A383-6 | Real installed import and actual CLI artifact, held-state, both destination resolution and zero actual revisions on recompare |
| local | semantic mutants | Restore old one-Text gate, slice encoded bytes, permit nested/CDATA, omit escaping or space policy, reorder checked validation | Each reached mutant must fail the relevant semantic assertion on a successfully built binary, then restore actual source. Do not count unreachable or compile-only failures |
| local completion | scoped | `/verify --scoped F-X383`, independent repeated `/microscope` | Required applicable checks and actual zero defects, smells and nitpicks before prepare |
| final integrated | union | `/verify --full`, original comparison suites, installed Python/CLI, native Word and applicable risk riders | Full current acceptance with preserved source/Field/resource behavior and external provenance |

Use the pinned toolchain, locked/offline two-job Cargo and exclusive assigned target only after a separate compiler grant. Batch cases sharing the binary. Preserve actual old/fixed source pins, selectors, logs, first errors, built artifacts, source-restoration proof and actual wait receipts. No test, formatting, compiler, native or policy execution occurred while writing this draft.

## HLD impact

- `docs/hld/03-architecture.md`, selected text reference/scalar publication contract.
- `docs/hld/10-bindings-spec.md`, bounded comparison behavior and unchanged public consumer contract.
- `docs/hld/12-testing-strategy.md`, discriminating references, opaque cuts, strict source and public destination regressions.

HLD04's current source authority already applies. HLD14 is the existing registration, not an implementation history. No incidental spec edits are proposed.

## Risk routing

Matched `.claude/skills/risk-routing.md` rows are parser/serializer, shared semantic behavior, grammar/scope/empty collection, contributed PR acceptance and compatibility. Read HLD04/HLD06 and differential-testing. Add exact opaque-byte preservation, qualified valid/invalid XML controls, same-input public consumer checks, zero/one/many event cases and pinned donor/primary provenance. Existing PyO3 consumers also require the integrated binding/WASM rider and correct workspace exclusions. No public signature or dependency graph changes are intended. Publication dry-run and compatibility union remain final gates where the published behavior change earns them. No external oracle result is claimed. Pin actual external version/artifact when that final evidence is obtained.

## Hash harness

Expected unchanged for all49 immutable baseline entries and the seven required samples. New regression fixtures are not permission to re-record a baseline. An unexplained delta blocks acceptance. Preserve original79 flat/5 linear and all numerical budgets, F-X286 whole-state/memory, F-X287 V1/Q28/Q29, Source/Field, user's Word session, hosted CI, three-host SemVer, F-X321 and final review/close gates. This narrow draft provides no performance or final qualification credit.

## Implementation checklist

- [x] Independent contract review, INT disposition and approval, then normal claim/start with current source pins.
- [x] Confirm fixture qualification and actual public old-source semantic RED before the bounded helper repair.
- [x] Preserve both caller policies, original checked parse/read/error order, all unrelated test bodies and source proofs.
- [x] Actual GREEN, both destinations, strict wrong-source and malformed/opaque controls, semantic mutants and source restoration.
- [x] Installed binding/CLI evidence, applicable scoped gate and repeated independent clean microscope.
- [x] Implement listed HLD impact and prepare structured handoff with honest pending final riders.
- [ ] Integrate and complete final union before final acceptance.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-135 | F-X383, A383-1 through A383-7, neighboring comparison owners | Recommend the existing checked-model plus depth-one Text/GeneralRef gate repair only. Keep exact current public options, source authority and excluded opaque grammar | Answered. INT adopts this exact mechanism after actual independent contract pass1, with all runtime and final evidence still pending |

No new sprint-wide Q is allocated. The unavailable original Issue453 artifact is evidence debt, not permission to fabricate a case or narrow its retained promise. Escalate any newly required policy or provider to INT before implementation.

## Contract closure

Every promised callable is an existing Native/Python/CLI path in the consumer map. No new raw XML public input or projection is introduced. Current model parsing, absent/no-op behavior, imported opaque preservation, private DeletedText handling, options, physical owner selection and both publishers are explicitly bounded above. First errors and source effects remain mandatory. The smallest repair is source-supported but uncompiled and unexecuted. This sole draft does not approve, claim, implement or qualify F-X383, does not reopen a completed provider, and does not satisfy the original unavailable pair or any final gate.


## INT approval after independent contract pass1

INT approves the unchanged bounded mechanism under Q-S961-INT-135 after actual independent contract pass1 reports0defects/0smells/0nitpicks. The reviewer authored neither the plan nor the intake ENTITY direction. The assessed draft SHA256 be5d699276b3350e392b8048a6202a6e572213132c0aceff7fc6749aeac611ea is preserved in CP47, actual manifest601bb7f7570eb769c74a388173899cbd13108c77bbd8f82db066f08724ac8247. The actual review SHA256 is ea20176ab23bf2ff7b8b292ac915fd9e9550abcaed221a9c2db989743115c936. Status and decision disposition change here, with no mechanism, acceptance row, source pin or evidence waiver. Earlier draft statements retain their preparation-time meaning. Normal claim/start remains pending and all actual old/fixed, installed, mutant, HLD/scoped/microscope, original-input and final union obligations remain due. No implementation is authorized while the sprint design boundary still has unfinished drafts.

## Q-S961-INT-798, correct newly tracked review prose

Register under S96.1 F-X383 delivery housekeeping. The local planning checkpoint made historical review records tracked. The required prose gate then found62 lines with77 prose semicolons. Independent punctuation-only pass1 cites every affected path and line. INT adopts its exact sentence-boundary and enumeration corrections. Original review preimages and before/after hashes are preserved in .claude/scratch/S96.1-q798-prose-repair-20261124. Historical digest references continue to identify those original preimages. No technical conclusion, runtime observation or product behavior changes. Required clean prose gate and independent correction assessment follow. NextQ799.

Q798 disposition: independent correction pass2 reports0 defects,0 smells and0 nitpicks. All45 preimage/current hash pairs,62 exact changed lines and77 punctuation substitutions authenticate. Root adopts the correction, with original source/runtime conclusions and historical digest identities preserved. Actual prose gate returns0,26 generated adapters remain synchronized and diff check passes. No product qualification or formal story completion is claimed.

## Q-S961-INT-799, distinguish textbox revision projection from saved owner text

Register this S96.1 finding under F-X383. Actual fixed-source owner regression reached the textbox case and observed two revision records with empty projected text, after six ordinary owner iterations passed. Worker test at comparison.rs:25746 imposed the same StoryRevision.text scalar assertion on every owner. Canonical revision.rs:1820-1862 returns empty text for an owner outside its admitted snapshot projection, and :1656 distinguishes independently modeled textbox stories from opaque outer traversal. No missing textbox revision or failed comparison has been established. The later complex donor cases were not reached and remain unqualified.

INT adopts a test-only correction to match A383-3. Keep exactly two actual textbox records, expected kinds and exact physical StoryId. Assert decoded deletion ampersand and insertion plus in the selected saved textbox revision wrappers, with both literal saved/reopened destinations, opaque sentinel and zero actual revisions after recompare. Package-wide substring presence is insufficient. Ordinary owner and complex body/header text expectations remain unchanged. No revision projection repair, new admission or product-scope expansion is authorized. Required affected execution and independent final microscope remain pending. NextQ800.

## Q-S961-INT-800 to Q-S961-INT-802, complete F383 implementation discriminators

Independent F383 microscope pass1 reports3 defects,0 smells and0 nitpicks in the frozen six-file implementation diff. Register each under S96.1 F-X383. Q800 is D1 at worker comparison.rs:25535,25574,25593,25607. Existing wrong ordinal, changed payload and duplicate-range controls do not supply an equal-text distinct physical owner or actual rebound namespace context. INT adopts independently issued owner/context publisher controls with qualified positive and unchanged destination on actual refusal. Q801 is D2 at worker test_python_docx_parity.py:1859-1867. The public installed recipe retains strings but no supported handle across comparison. INT adopts actual held/fresh post-success observations and current no-op/refusal retention controls, preserving both destinations and recompare assertions. Q802 is D3 at worker comparison.rs:25354-25379. Separate malformed and opaque cases plus a lexical/range joint fault do not distinguish checked parsing after shape. INT adopts a compound malformed-reference and opaque selected-leaf control requiring actual Error::Oxml before shape Error::Other, plus the reached compiled validation-order mutant.

These are missing promised test discriminators, not established production defects in the four-line Text/GeneralRef repair. Preserve existing cases and public contracts. Separate remediation in existing carriers, affected actual execution and independent pass2 must reach0 defects,0 smells and0 nitpicks. Report SHA256c81f23c40b13cec5c2e1fcdde905cc8dfc258a1fef1bef8962c445a3eec78e89. All consumer, mutant, scoped and final gates remain due. NextQ803.

Q799 final factual disposition: actual diagnostic records are both Body /word/document.xml owner_index0 fingerprint13830328908793027302, while the stronger assertion selected a TextBox identity. Current document.rs:42452-42484 documents containing-story fallback, and paired_story_owners at :20701-20755 establishes the pairing route. INT adopts the existing whole-drawing comparison witness. Require the actual fresh Body StoryId including fingerprint, two expected revision kinds, exactly one qualified textbox inside each real revision wrapper, literal original and edited textbox payloads with sentinel, no additional unowned textbox and both resolved/reopened single-textbox destinations followed by zero actual revisions on recompare. The original fixture has one physical textbox and the tracked replacement has two destination copies. No inner-textbox scalar revision claim, identity weakening or production-policy change follows. Required execution and independent affected review remain open.

## Q-S961-INT-804, count empty textbox owners in the F383 test observer

Register under S96.1 F-X383. After the independently clean pass2, the worker identified that its own qualified textbox counter at comparison.rs:25793-25815 handles paired Start/End but ignores Empty txbxContent. The no-extra-owner assertion at :25924 therefore misses an extra empty owner. INT adopts the smallest test-only correction: count the actual qualified Empty event using its measured source range and include a finite paired-plus-empty observation control proving both owners are counted. No product grammar, public behavior or revision policy changes. Existing positive fixtures contain nonempty boxes, so retain their actual consumer evidence with exact patch isolation. Required affected observer/owner execution and independent pass3 remain pending. NextQ805.

## Q-S961-INT-807 and Q-S961-INT-808, repair F383 test-only lint findings

Register both under S96.1 F-X383. Required scoped Clippy found Q807, reversed_empty_ranges at worker comparison.rs:25393, and Q808, useless_format at :25777. INT adopts the explicit Range { start: 9, end: 1 } representation for the same deliberate invalid scalar input, and the identical constant raw XML literal followed by to_owned. No input, assertion, product rule or public behavior changes. Preserve the failed Clippy log and exact forward/inverse patch. Corrected Clippy, the two affected cases and independent affected pass4 must pass. All six prior compiled semantic mutants retain their actual historical identities subject to precise equivalence proof. NextQ809.
