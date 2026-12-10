# F-X393, Borrow replay Source bytes without duplicate retained buffers

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X331
**Test gate**: regression

## Problem

At the design base, `crates/rdocx/src/template.rs:1670` stores both owned raw bytes and a retained `ScopedWordSource` in `TemplateReplay`. Its `from_source` repeats the already produced Source solely to finish that second carrier into raw. The per-item replay at :1735 and :1877 repeats the same pattern after selection, nested assembly and scalar formatting. Equality, length, parsing and assembly consumers generally need a borrowed slice, while actual publishers and independent imported copies have separate ownership needs. Removing a representation copy must not remove a real producer or its charge.

Q-S961-INT-175 registers this finding separately from F-X362 inventory range borrowing. Historical Source5 session49018 reached final replay join success and repeat entry before the unchanged public preflight Err. The final repeat success marker was not reached. Its exact lower guard, allowance and coverage remain UNKNOWN. This is not an executed current-canonical RED, evidence of an incorrect quota or proof of sufficient Native read eligibility.

## Spec reference

- `docs/hld/03-architecture.md`, opening operation-local value/Source ownership rules. A borrowed byte view grants no reader, writer or input role.
- `docs/hld/04-opc-and-packaging.md`, `Checked Word operation source ownership` at :2494 and the template source publication rules. Preserve staged publication, checked maps, raw bytes and real output reservations.
- `docs/hld/10-bindings-spec.md`, checked template owner/source coordinates and `template_replaceable_texts` near :5739. Word parsing, placeholder walking and writer authority remain distinct.
- `docs/hld/12-testing-strategy.md`, `Test taxonomy` at :320, constructed fixtures, source-bound regressions and the existing installed/native final qualification.
- `docs/hld/14-development-backlog.md`, Q175 and `F-X393, Borrow replay Source bytes without duplicate retained buffers` at :10691, plus F-X362's composed acceptance.
- `.claude/skills/differential-testing.md`, `Composition and discriminating fixtures`. Internal byte agreement is regression evidence, not external application parity.

## Source facts and scope

Historical drafting base is canonical `sprint/s96.1` HEAD `c3dc4bfa`. Actual status contains the pre-existing modified F353 plan and untracked sole F386 plan. This draft does not adopt or change either. F393 is pending in BACKLOG and CURRENT_SPRINT. At that historical drafting epoch, no implementation or claim existed.

The canonical ignored `F393-replay-storage-readiness1` packet, manifest `58bc180d0587ed242e5c120a9b04681bfcc98210bacf045ae2d0e2b54b792b74`, preserves complete Source snapshots, fullstats, 20 consumer groups and 78 lexical references. Those are documentary facts, not a second plan. The four files at that historical drafting epoch matched these pins:

| File | SHA256 |
| --- | --- |
| `crates/rdocx/src/template.rs` | `fe5af81c36e04d1b24c4ecf8d0c455eadf2865de774647f765e3fd4b4c9b05b2` |
| `crates/rdocx/src/document.rs` | `6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87` |
| `crates/rdocx-oxml/src/document.rs` | `3863ab1f80ca34ac3a19b16a9f03ccac8cb0c6c3bfd6b80b2f95ea8e1e955235` |
| `crates/rdocx-oxml/src/text.rs` | `77b779b18603be968129a57f3a2323505a147ac854ee03e5beeb1c2b28c5a20f` |

Production scope is private storage and its consumers in existing `template.rs`. Native document/lower files are read contracts and genuine-copy controls, not production repair targets. Tests may extend existing `template.rs`, Native `document.rs` and `tests/integration_test.rs` carriers. No new source file, test binary, crate, module, feature or public API. F362 retains ownership of Program/Item inventory storage and the current reader correspondence domain.

## Approach

Use this single complete private representation and method contract in existing `template.rs`:

```rust
enum TemplateReplay {
    Scoped(rdocx_oxml::document::ScopedWordSource),
    Unscoped(Vec<u8>),
}

impl TemplateReplay {
    fn bytes(&self) -> &[u8];
    fn into_bytes(
        self,
        operation: &mut rdocx_oxml::document::ScopedWordOperation<'_>,
    ) -> Result<Vec<u8>>;
}
```

The semicolon declarations describe signatures only. `bytes` matches the two actual variants and returns the existing slice. `ScopedWordSource::as_bytes` already exists at lower `document.rs:5764`. `into_bytes` consumes the variant, calling the existing `operation.finish_source(source)` for Scoped and moving the existing Vec for Unscoped. No clone, composition, serialization, reader, allocation, allowance or role registration occurs in either method. Existing finish validates the operation before moving bytes. Do not derive Clone or introduce an Arc to make byte ownership appear shared.

Both storage kinds exist today: Source-backed selected/assembled output and genuinely unscoped legacy byte output. They justify a concrete enum without a trait or generic. Remove the old forwarding `from_source` conversion. Construct `Scoped` directly immediately after an actual checked same-operation producer succeeds, and construct `Unscoped` only from the existing unscoped producer. Existing `replay_program` and `replay_program_blocks` retain their arguments and `Result<TemplateReplay>` return. The enum is private and exposes nothing in Rust bindings, Python, WASM or CLI.

Replace each per-item `raw_source` plus `raw` pair with one owned `TemplateReplay`. Keep its selection compose, source-aware namespace closure, formatter and actual nested assembly. A successful produced Source becomes the scoped variant without a second repeat merely for a readable Vec. Borrow byte slices for comparisons, lengths, existing fragment parsers and borrowed assembly pieces. Match variants explicitly where source maps are needed. Call `into_bytes` only when an owned fallback actually consumes the result and no retained Source owner is still needed.

For alias root restoration, keep the already bounds-checked relative range into the still immutable item until nested collection ends. Reborrow its original bytes when needed. Do not retain a slice across a move/replacement of the item, hoist the fallible original-root parse before child replay or materialize a Source-backed alias with hidden `to_vec`. Actual Rust borrow and drop feasibility is pending compilation. An inability to preserve these constraints returns to design rather than broadening the scope silently.

### Producer and error boundaries

Every Scoped constructor must be traced to the same operation's successful existing compose, repeat, format, namespace/body or selection producer. No arbitrary foreign Source becomes valid by enum construction. Keep each real producer at its original call position. No fresh empty composition, early reader, allocation or callback is introduced to validate the enum. Borrowed bytes do not confer eligibility, Source/current/Field input membership or a new publication lease.

Removing redundant full carrier production intentionally removes its allocation, copy demand and any refusal caused solely by that extra production. This is the one intended resource behavior change under Q175. It is not a promise to preserve an error from work deliberately removed. All real producers retain their own current operation, sticky refusal, bounds, namespace and error behavior. Cross-consumer tests must demonstrate that unrelated earlier and later failures keep their type/message/atomicity and ordering. Do not increase quota, clear sticky state, swallow a producer error or choose Unscoped after a scoped refusal.

The following real independent copies remain unchanged:

1. Each repeated import gets its actual produced Source occurrence through existing `repeat_source` and importer, retaining first-copy bookmark and reference rules.
2. The empty replay path keeps its first actual `repeat_source(current)` result. Only the additional `from_source` copy is removed.
3. Native `template_publish_program_source` at `document.rs:53914` keeps its updated Source plus actual package-owned bytes. Its repeat/finish before `set_story_source_xml_in` remains charged.
4. `template_require_cell_source` at `document.rs:53876` keeps the owned parser input while retaining its original Source. F393 does not add a lower range reader.
5. Namespace/wrapper/body extraction and actual selected/aggregate output composition remain real producers. Existing genuinely unscoped writers and owned fragment copies remain in their original branches.

If a consumer really needs both retained Source and an independent Vec, it must keep its existing paid repeat/finish. No new lower/package storage API is proposed to elide that publication cost.

## Consumer map

Citations refer to the pinned current sources. C01 to C20 correspond to the readiness audit and are the exhaustive implementation work list.

| Row | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
| --- | --- | --- | --- |
| C01 | `template.rs:1670`, TemplateReplay and old from_source | One variant, borrowed read, consuming move | Construction, read, drop |
| C02 | :1735, per-item initial selection | Keep range compose, remove second scoped carrier. Preserve Unscoped item clone | Selected source, item read |
| C03 | :1772, alias source and child replay | Checked relative range into immutable item, real child selector and root parse order | Before/after nested replay |
| C04 | :1811, paired child root restoration | Match all Scoped/Unscoped parent/child combinations. Keep scoped restoration compose. Consume scoped child only for real owned fallback | Namespace restoration, failure |
| C05 | :1858, nested sorting/join/splice | Keep overlap check, paid join and reverse unscoped splice order | Before/after child replacement |
| C06 | :1894, scalar branch | Move scoped item through close/register/format. Keep raw paragraph parse/writer/reservation | Callback once, formatted output |
| C07 | :1954, gap and item output list | Keep Program gap validation and scoped gap producer. Store enum without empty duplicate placeholder | Gap/item collection |
| C08 | :1995, repeat fragment and importer selection | Keep per-copy independent produced Source, legacy fragment and first-copy policy | Zero/one/many imports |
| C09 | :2064, imported table-row slicing | Bounds/length read borrows. Scoped selected output stays paid, no duplicate scoped raw slice | Row wrapper removal |
| C10 | :2112, document wrapper/body extraction | Preserve scoped wrapper/body producer and genuine unscoped fragment | Qualified body and namespace output |
| C11 | :2151, block aggregate | Borrow all pieces only through compose, then own its one Source | Aggregate production |
| C12 | :2209, empty/required-paragraph replay | Keep first produced occurrence and raw legacy clone, remove representation-only duplicate | Empty output and required cell |
| C13 | :2237, final root assembly | Preserve canonical root selection, prefix/suffix compose and cell requirement. Consume raw output at real splice | Final replay output |
| C14 | :3042, structural publication loop | Borrow equality before move. Scoped publisher or unchanged raw invalidation/publisher | Staged structural edit |
| C15 | :3137, copied related-story publication | Same storage rule with actual origin/part/copy binding | Header/footer/note copy |
| C16 | :3194, final expanded publication | Same equality/move with existing expanded binding/error policy | Final publish and commit |
| C17 | Native `document.rs:53914`, Source publisher | Required independent package bytes and retained Source stay paid and unchanged | Package/source installation |
| C18 | Native :53876, required-cell parser | Owned grammar input and paragraph insertion stay paid and unchanged | Read, decide, optional insertion |
| C19 | Native :54041, repeated importer | Existing Source/Bytes selection, namespace, identifiers and correspondence unchanged | Real imported copy |
| C20 | Native :16276, authoritative body source | Existing physical body/section/namespace selector and producers unchanged | Fragment extraction |

Scope includes existing body/header/footer/comment/footnote/endnote/glossary owners and nested table/cell/control/textbox programs already admitted by the caller. It adds no admitted payload grammar or parent. Unnamed related-story removal, copied-story suppression and original formatter locations are unchanged. Unsupported input retains its original refusal, not a new fallback. Numeric public defaults, setters, units, None/empty contracts and public live handles are unchanged because no public surface changes.

## Behavior contracts and evidence

| Surface or placement | Exact behavior | Primary source | Local discriminator or pending evidence |
| --- | --- | --- | --- |
| Borrowed read | Same byte sequence and actual backing address while its one Scoped owner stays live, no second Source/Vec just for reading | Lower `document.rs:5764`, Native C01 to C07 | R1 pointer/work observation and public output, actual RED pending |
| Consuming read | Existing `finish_source` checks operation and moves Source bytes. Unscoped Vec moves directly | Lower :8476 | R2 scoped/raw/mixed fallbacks and foreign operation refusal |
| Real copy | Import/parser/publication still owns its distinct output and retains actual resource failure | Lower :7348/:8410 and Native C17 to C20 | R3/R5, no fake lower ledger observations |
| XML | Same qualified parents, physical owner ranges, unknown siblings, prefix/scope, child order and payload bytes | C03 to C13 and existing selectors | R2/R4, same-input saved part comparison and final schema/Word |
| Staged edits | All outputs remain local to candidate. Equality borrows before branch consumes. Existing invalidation only on unscoped publisher | C14 to C16 | R4/R5 caller package/model unchanged on error |
| Callbacks/errors | Keep real producer and callback order, not duplicate-copy refusal. No scoped-error-to-raw fallback | Existing formatter/replay bodies | R4/R5 original type/message/priority and call count |
| Finalization | Bindings/unnamed parts/charts then prepare-and-reopen, explicit evaluation drop, commit in current order | `template.rs:3210` onward | R5 late failures and no early commit |
| Public consumers | Same legacy/versioned/formatter Native template routes and installed public callers | Existing facade/binding contract | R4 same inputs, final installed/CLI union |
| Resource units | Native observation counts whole replay carrier attempts/completions/bytes only. It is not lower Field demand, allowance, RSS or eligibility | Actual repeat callsites, lower opaque ledger | R1/R3 meaningful counts plus real outputs/refusals |

Borrowed slices cannot outlive their enum or escape evaluation/operation. Composition pieces borrow synchronously until the real producer returns. An item cannot be replaced while an alias slice is in use. Move/drop behavior must retain actual Source/map/publication lifetimes and original lock/error order. No `Arc` cloning is introduced as permission to avoid a charge. Source equality or a live owner does not certify the current model/package pair.

## Dependency readiness

BACKLOG:913 and CURRENT_SPRINT:71 record F331 done. Its sole plan is approved and preserves first-copy bookmark/reference policy. Before implementation, Root must verify its actual integrated ancestor remains in the implementation Base and preserve its named existing regressions. No reopened F331 work or requalification is inferred by this draft.

F362 is a consumer, not a provider for F393. F393 must be completed/integrated before F362's full LOCAL checkpoint. F393's genuine LOCAL is the conjunction of A1 to A10, R1 to R6, the named applicable existing regressions, actual mutation kills, clean independent microscope, changed HLD intent and scoped verification on the identified fixed Source. Root integration must be an ancestor of F362's later Base. Approval or a passing storage test alone cannot unblock F362. This does not mark any dependency done now.

Hard202, SAMEreaderArc, factory0, sufficient current-source eligibility and all original 18 F362 criteria remain F362's composed acceptance. They are not asserted by F393 LOCAL. No capability/status/ledger credit is written until the proper workflow and actual evidence qualify it.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
| --- | --- | --- | --- | --- | --- |
| A1 | One ordinary no-tag scoped item, then 8 items, actual current Source | Exact old/fixed deciding resource or duplicate-copy observation, fixed has no representation-only full Source/Vec carrier | C01/C02/C05/C11 | R1 | Current-source RED and fixed run pending |
| A2 | Source-backed reads through comparisons, parsing and assembly | Exact bytes/backing lifetime without new output/reader/role | C01 to C07/C09/C11/C13 | R1/R2 | Independent Source/microscope proof |
| A3 | Genuine Unscoped and each mixed parent/child branch | Existing raw output/order/refusal, no silent scoped refusal fallback. Consuming move preserves actual operation check | C03 to C07/C09/C10/C13 | R2 | Installed/native final union |
| A4 | Zero/one/three real repeated copies and required empty cell | Independent owned/imported output still produced/charged, original bookmark policy and required paragraph retained | C08/C12/C18/C19 | R3 | F331 existing regressions and schema/Word |
| A5 | Real scalar plus formatter callback and nested/control/textbox output | Same callback count/location, actual namespace/root/raw payload and operand behavior | C03/C04/C06/C10 | R4 | Final installed binding/CLI and Word |
| A6 | Gap, table-row wrapper, prefix/suffix and body extraction | Exact coordinates, qualified order and opaque payload, genuine selected production remains | C05/C07/C09/C10/C11/C13/C20 | R2/R4 | Final schema/Word/raw preservation |
| A7 | Body and each admitted related physical owner | Same actual selected part, original/copied binding and staged publication, unrelated members unchanged | C14/C15/C16/C17 | R4/R6 | Native/installed union, no reduced owner claim |
| A8 | Stale/foreign Source, callback/namespace/import/resource errors and late failure | Original real error priority/type/message, caller model/package atomic. No early commit or fresh credit | All | R5 | Independent review and final resource union |
| A9 | Required package bytes and parser-owned Source survive optimization | Independent owned buffers remain paid. No hidden Source to_vec, alias/role/quota shortcut | C08/C17/C18/C19/C20 | R3/R5 | Mutation/disassembly-free source audit and actual real refusal |
| A10 | Fixed Source on same successful profile/input with 0/1/8 replay items | Native attempt/completion/byte observations track only actual carrier work, representation copies zero. No claimed lower values, timing or RSS speedup | All storage sites | R1/R3 | Native/RSS/timing qualification remains final |
| A11 | F393 integrated and F362 composition still pending | Consumer sees completed ancestor and unchanged hard202/SAMEreaderArc/factory0 obligations | F362 | Provider evidence check | Actual composed F362 LOCAL due |
| A12 | Whole final output set and declared intentional resource delta | 49 baseline entries unchanged, no unexplained serialized or pixel delta | All | Applicable scoped regressions | Full harness/Word/schema/SemVer/CI/F286 union |

## Test matrix

R1 to R6 are six proposed tests in existing carriers. These are names/contracts, not actual executions.

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
| --- | --- | --- | --- |
| R1 `replay_reads_keep_one_scoped_output` | No-tag ordinary paragraph with one then 8 items, plus empty 0-item control, current exact Source | Identify old duplicate work/actual failure, fixed no representation repeat and equal bytes. No hidden allocation behind read | Keep old repeat, hide to_vec, alias a second carrier |
| R2 `replay_mixed_storage_preserves_nested_bytes` | Scoped/unscoped parent crossed with scoped/unscoped child, repeated alias root, opaque sibling, table-row wrapper | All four valid combinations preserve bounds/root/order and actual output, with incompatible overlap refusal | Drop Source before deciding fallback, slice wrong interval, change reverse splice |
| R3 `replay_real_output_copies_remain_charged` | 0/1/3 import copies, empty required cell, final scoped package publication | Distinct real copies and actual saturation/refusal preserved. Lower numeric ledger remains unobserved unless existing qualified observation proves it | Elide importer/parser/publisher repeat or renew original input |
| R4 `replay_storage_keeps_public_template_context` | Real nested scalar, legacy/versioned/formatter, direct body and each related owner, copied H/F origin | Same exact raw/namespace/body/member facts, actual callback once/original location, save/reopen agreement | Wrong owner/context, extra callback, namespace normalization, source/raw branch swap |
| R5 `replay_storage_preserves_failure_atomicity` | Foreign/stale operation, malformed namespace, callback Err, resource refusal before/after real production, final reopen failure | Literal real error/priority and unchanged caller package/model, proper drop before commit | Clear sticky failure, eager producer/reader, raw fallback after scoped error, early commit |
| R6 `replay_related_owner_outputs_survive_reopen` | Repeated bookmark range with outside reference, copied H/F and note/comment/glossary resources | Selected old/fresh owner and all unrelated part/resource facts agree through actual reopen | Broken F331 first-copy policy, missing related output or stale binding |

These combine risk axes rather than every Cartesian product. Unaffected layout algorithms, public unit conversion and setter surfaces get no new tests. Scope does not add a new grammar. Existing raw/scoped parent forms must actually be admitted before their later behavior is credited. A compile failure is not RED, and an early refusal leaves later stages unreached. If a proposed current-source fixture does not reach the consumer, preserve that result and design a genuine admitted discriminator before implementation credit.

## Rejected alternatives

- Keep both raw and Source, replacing the duplicate with an unmetered `to_vec`. It preserves the defect and loses real work accounting.
- Share new Arc-backed lower bytes or add a shipping read accessor. Existing `as_bytes` suffices for reads, lower storage/package ownership is outside scope.
- Remove every repeat in replay and publication. Importer, parser and package consumers genuinely need owned outputs.
- Add an early no-tag return or broadly safe Field predicate. That bypasses real grammar/current-source/resource work and does not establish F362 eligibility.
- Increase allowance or mark repeated bytes Original/current/Field input. Repeated output is not fresh input.
- Treat historical Source5 failure as current product RED or hard202 success. Its source, observed layer and missing lower values do not support either.

## Test plan

The story's test gate is **regression**. No test, compiler, mutation or oracle has run for this draft.

| Timing | Category | Test | Asserts |
| --- | --- | --- | --- |
| Before implementation, exact isolated current Base | regression | R1 to R6 test-only preparation in existing carriers, bounded actual run | At least one genuine current-source duplicate-copy RED with admitted premises. Preserve exact source/build/profile/artifact/first failure |
| Fixed Source, same fixtures/profile | regression | R1 to R6, existing `template_repeated_json_copies_refuse_atomically_without_unused_sibling_credit` and `template_nonemitting_repeated_scalars_do_not_produce_text` | A1 to A10, real refusal/callback and no extra input credit |
| Fixed public composition | integration | Existing `template_range_first_copy_keeps_its_bookmark_names`, `template_range_copies_get_their_own_header_and_references`, `template_reference_slots_preserve_instruction_spelling`, plus R4/R6 | Actual F331 caller policy, copied physical owners and saved output |
| Local meaningful mutations | regression | Independently compiled bounded mutations in existing bodies | Restore representation repeat, hidden raw clone, wrong mixed branch, remove real importer/parser/publisher copy, skip invalidation, early commit. Each must fail its actual named semantic/work assertion, not compile/setup |
| Scoped completion | workflow | `/microscope F-X393 --working`, `/verify --scoped F-X393` | 0 defects/smells/nitpicks, actual scoped build/artifact/semantic/prose/drift/HLD gates |
| Final integrated sprint | golden/oracle/risk | `/verify --full`, hash49, existing SDK Office2019/2021 MaxErrors0 and Word16.115 session, Native/Python/CLI/typing/three-host SemVer/authorized hosted CI/F286 campaign | Final composition only, no per-worker whole suite or oracle rerun |

Use the prescribed Rust1.97.1 toolchain, `--locked --offline --jobs 2`, stack8388608, exclusive per-tree target and reviewed finite actual wait/archive/first-error protocol. Scoped checks may typecheck production first, then one combined existing binary build and serial bounded selectors. Any profile/cache change needs explicit control applicability, no forced freshness or baseline re-recording.

For R1/R3, first use real published outputs/refusals and existing Source byte backing identity. If additional counts are required, add only bounded Native `cfg(test)` primitive observations in existing `template.rs` at actual duplicate-copy/producer callsites: attempts, completed calls and full carrier byte lengths. Observe actual returned Result before classification, gate before observation allocation, retain disabled/enabled firstResult and caller state equality. These are Native full-carrier observations, never lower Field debit or permission. No production flag, new lower cfg export, shipping getter, second reader, post-result getter or fake purity proof. Observation placement, public discriminator and exact tests require separate Source assessment before runtime.

## HLD impact

- `docs/hld/03-architecture.md`: state the concrete private replay value ownership and synchronous byte loans, without Source authority changes.
- `docs/hld/04-opc-and-packaging.md`: separate representation reads from actual imported/parser/package output production and preserve checked publication/raw ordering.
- `docs/hld/10-bindings-spec.md`: document unchanged public template behavior, existing ownership/refusal and scoped/raw publication contracts.
- `docs/hld/12-testing-strategy.md`: source-bound replay regression/work observations, mixed-kind/owner/late-error controls and retained final qualification.
- `docs/hld/14-development-backlog.md`: reconcile F393 implemented scope and F362 provider edge with actual local/final evidence limits.

Implement exactly this HLD intent list before implementation freeze and verification. This draft changes none of those files and writes no changelog into them.

## Risk routing

| Matched trigger | Reading | Added evidence |
| --- | --- | --- |
| Parser/serializer and XML relocation across contexts | HLD04 checked Source publication, HLD06 sequence/raw preservation principle, HLD10 template rules | R2/R4 namespace/root/order/raw inverse and final SDK/Word. No presentation code changes |
| Shared semantic consumers and empty/grammar scope | Differential-testing composition guidance and design validation | All C01 to C20, real same-input legacy/versioned/formatter/related/scoped/unscoped and zero/one/many controls |
| Bounded-work optimization | Design performance contract and verify artifact semantics | Current-source RED, exact Native work unit, pinned successful profile/artifacts and mandatory real-copy controls. Timing/RSS remain final, no invented cap |
| Ownership/current read facts | Architecture and differential-testing publisher coverage | Actual stale/foreign/current model/package and drop/refusal tests, without new cache or eligibility claim |
| Binding consumers | HLD10 | Same public callers and final installed typing/WASM/CLI union, no binding signature change. Workspace final excludes binding crates where required |

No new dependency edge beyond completed F331, no feature flag, unit conversion, external oracle claim or crate graph change. F362's extra provider edge is already registered. Final riders run once in the integrated union and never replace local tests.

## Hash harness

Expected unchanged for all49entries. No re-recording is permitted. Ordinary successful output bytes and serialized namespace/order are unchanged. The intended difference is removal of redundant replay materialization/resource refusal, not silent XML normalization. Any observed sample/output delta blocks until separately explained and independently reviewed under the repository behavior-change rule.

## Implementation checklist

- [x] Actual independent contract pass1 is clean, INT approval recorded under Q175.
- [x] Rechecked claim Base6553701b, Source pins, completed F331 ancestry, caller inventory and Q175.
- [x] Prepared exact tests and qualified fresh current-Base R1 semantic RED before product changes.
- [x] Implemented private enum/read/move and C01 to C16, preserving C17 to C20 real producers.
- [x] Qualified local borrow/drop/namespace/error and R1 to R6 correspondence on exact fixed Source under the adopted Q865 local differential method.
- [x] Qualified the adopted finite mutation methods and exact restorations: 12 distinct sensitivities, M12 survivor and four HELD classes explicitly uncredited.
- [x] Implemented all five HLD impact sections, clean independent full microscope2 and actual scoped final2 verification.
- [x] Prepared and integrated through workflow at f513eacb, retaining full F362 composition and final rider debt explicitly.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
| --- | --- | --- | --- |
| Q-S961-INT-175 | F393 A1 to A12, F362 composed LOCAL | Use one private Scoped/Unscoped storage, borrow reads, consume at genuine owned use, keep independent importer/parser/publication charges and all current-source authority | INT adopted direction for design in HLD14/registered S96.1. INT approved this mechanism after actual clean independent full contract pass1, not a new user question |

No additional product choice is deferred to the absent user. Current-source RED, exact Rust borrowing, real-copy resource/error correspondence and sufficient F362 eligibility are factual proof work with explicit pending gates. If a caller cannot satisfy the concrete ownership contract, return that actual conflict to INT for a scoped revision rather than adding a hidden clone or widening Source authority. This sole plan is approved. Implementation claim, actual current-source proof and all completion gates remain separate.


## INT approval and contract closure

INT approves the complete proposed contract under the standing user ruling for Q175 after actual nonauthor full contract pass1,0defects/0smells/0nitpicks. Report SHA256 is fa4ef0de5df42a866f7b0831a9e0b971c4971534a065a64712bca34bda7be03a, assessing draft5848108c and all20consumer groups. Root read the whole plan and report. This approval changes no callable, consumer, acceptance row, work unit, test or HLD impact from that assessed mechanism. F331 is completed, with integrated ancestry still rechecked before claim. The sprint's remaining draft-design gate still applies before new product implementation. No claim, Source change, current-source RED, F393LOCAL, F362provider or final acceptance is recorded.


## Replay zero-row fixture inventory premise, Q-S961-INT-414

INT registers Q414 under S96.1 F-X393 from actual R1 bodyd20ff3 exit101. Own compiler63366/4c1c67 exits0 with zero diagnostics and catalogue4195d5 positively discovers the exact selector once. The first disabled count0 donor succeeds with5739bytes, operation and inventory succeed, then actual programitems1 differs from expected0 at template.rs:6149. Parsing, evaluation, replay, observer and the final zero-copy assertion are unvisited. This is a qualifier premise defect, not intended duplicate-copy RED or a product regression. Preserve the original15member8276108f source and actual18memberb62cdfec runtime.

Adopt tracing the actual default section/preserved-node inventory and preparing a genuine section-free ordinary0/1/8fixture before its initial save when source facts support it. Keep the exact intended item counts, every Source/byte/backing/held-state assertion, disabled/enabled pair and final decision ordering. Do not repin0to1, omit the empty control, count a preserved structural node as an ordinary paragraph or hide an earlier error. A separate source correction and independent changed-source assessment precede new compilation/body. Existing required real copies remain. Formal status and provider acceptance are unchanged. NextQ415.


## Current R1 before-state RED adopted, 2026-11-21

Root fully read/adopts independent R1-runtime-pass2 with zero defects, zero smells and zero nitpicks. Reviewed section-free fixturec6243661 compiles on its own actualNativeLIB with zero diagnostics and positively discovers the exact selector. All six fresh disabled/enabled0/1/8runs pass actual model/inventory/Source/parser/evaluation/replay and byte/backing/held-state checks before the intended final zero-representation assertion fails. Q414 is corrected, with its original failed epoch preserved.

Observed physical representation carriers at C01/C02/C05 total1copy17bytes,4copies209bytes and18copies1553bytes for the three rows. C11 is a C01 subset and is not added. These are actual full-carrier observations, not lower Field debit, allowance, RSS or PAGE causality. The first final count0attemptassertion fails. Later finalassertions are individually unvisited although all actual rows remain recorded. Preserve19member9f342e2f and savedownexecutableddb41c255b6a06b915f1d4db2cabbfb4f2828593734941a0f4e119b153ad84e2. No product enum/fixed source, F393LOCAL, F362provider or final gate follows. Global draft barrier remains before formal product implementation.

## Q-S961-INT-791, reconcile the adopted F393 R1 review status

Normal documentary readiness reconciliation found a stale assessment-pending phrase in .claude/scratch/S96.1-run.json under continuation_20261120_current/F393_Q414_runtime/status. The adjacent runtime_review and the existing F393 plan/progress already record independent runtime pass2 as fully read and adopted. Evidence .claude/scratch/F-X393-readiness-reconciliation-20261124/READINESS.md, with input identities retained in its packet. INT adopts changing only that stale status phrase to reflect adopted bounded before-state RED, preserving all original outcomes, identities and remaining fixed-source/LOCAL debt. No repeat review or Native execution is required to obtain already recorded evidence.

F393 has an approved contract and adopted bounded R1 before-state RED. It remains pending, unclaimed, unimplemented and unintegrated. The global draft-design barrier, current Base/source and F331 ancestry revalidation, exclusive claim, fixed R1-R6 and genuine integrated LOCAL remain required before F362 can consume this provider. No product-source, formal status or dependency completion changed. Independent bounded metadata review will assess this correction. NextQ792.

Q791 metadata correction is independently reviewed with 0 defects, 0 smells and 0 nitpicks. Root fully consumed .claude/reviews/F-X393-q791-status-metadata-pass-1.md, SHA256 70525d52fdf4f4792ad9083363b593e2f4f8b5e2a272fd43ba094c6d615682f3, and adopts only the corrected bounded R1 review status. All fixed implementation, global draft barrier, claim, ancestry, integrated LOCAL and F362 dependency gates remain open. No formal status change or runtime occurred.

## Current claim reconciliation and parallel carrier ownership

INT rechecked F331 completed in the shared records and integration71b2cb7d as an ancestor of the actual sprint prefix. Current template.rs is eff8e412b9ad9f86b7e1f730c3111775942441f762e5ba5d80d51b4f74268ae8. Its intervening F365 callback-location mapping and F382 test fixture must remain intact. Current Native document.rs is ff641cb63d52b46ab2fcd6b826eae852555da015ded48fe91856e13c0725c9b1. Lower document.rs remains3863ab1f80ca34ac3a19b16a9f03ccac8cb0c6c3bfd6b80b2f95ea8e1e955235, and lower text.rs is c90347e665386f4fe8f0960fe8f9f5ab6e074d6df207619a4457d958b5ea15c8. Acknowledge actual current source before applying any historical fixture or evidence. No historical RED is relabelled current without applicability proof.

For this parallel claim, all new source and tests use the existing template.rs carrier. Existing named Native integration controls may run unchanged. F376 exclusively owns document.rs, table.rs, integration_test.rs, test_core.py and HTML. Preserve every R1-R6 criterion, including ordinary late failure and final reopen atomicity. The private document.rs staged-reopen test hook is unavailable from template.rs. Qualify an actual ordinary template-owned late-error fixture or return the concrete missing discriminator to INT before that requirement can pass. Do not introduce a hook, relax R5 or write the other worker carriers. This selects permitted existing test locations and adds no product contract or provider API.

HLD changes stay in the exact template/replay ownership sections and preserve neighboring table-merge and comparison intent. F393 has genuine completed F331 ancestry, while F362 remains a consumer requiring the full approved integrated LOCAL gate. The unchanged R1-R6, C01-C20, actual meaningful mutations, scoped verification, independent microscope and every named final rider remain binding.

## Q-S961-INT-853, keep real producer channels outside the representation premise

Register under S96.1 F-X393 from independent producer-observer source pass1, one defect and zero smells or nitpicks before fixed runtime. Extending observation arrays to six channels left two existing R1 comparisons matching four-channel slices against entire six-channel arrays. INT adopts only slicing the two right-hand repeat_ok and equal_bytes operands to the original first four channels. Preserve every representation premise and zero criterion, all real C08/C12 channels, source/backing/caller-state assertions and actual Result ordering. No compile or runtime failure has occurred at this finding and no RED credit is awarded. Obtain ended affected source review before fixed runtime. Full R2-R6, meaningful mutants, scoped gates and full independent microscope remain due. NextQ854.

## Q-S961-INT-854, isolate the actual paired-root restoration ownership cases

Register under S96.1 F-X393. Current R2 preparation cannot honestly select all four storage combinations by changing program source flags or transplanting ranges. INT adopts factoring the existing substantive C04 algorithm into one private helper in template.rs, proposed restore_paired_copy_root(parent: &TemplateReplay, relative: Range<usize>, child: TemplateReplay, operation: &mut ScopedWordOperation) -> Result<TemplateReplay>. The real caller invokes it only after its existing child replay, with the actual immutable parent and checked relative range.

Move the existing two-branch algorithm without changing error or producer order. Reborrow the checked original alias, parse its opening at the existing point, keep actual scoped composition for two Scoped inputs, and preserve consuming finish validation plus the existing owned fallback for the other combinations. Preserve every bounds, namespace, operation-ownership, real-copy and Result obligation. No Source origin is fabricated, no hidden alias clone or Source-to-raw permission bypass is added, and no public API, file, generic or flag changes. The helper owns real branch behavior and reduces the large replay body's ownership cases. R2 tests use actual same-operation Source producers and genuine unscoped bytes, with the full public R4/R6 context checks still required. Freeze and independently assess the extraction and its discriminators before fixed runtime. This is a private implementation refinement, not acceptance or a waiver of final-reopen R5. NextQ855.

## Q-S961-INT-856, correct the committed review prose and gate result

Register under S96.1 F-X393. The staged first-fixed-tests-source assessment contains five prohibited prose semicolons on one line. Its prose check reported one affected line, but INT allowed a shell command chain to continue and created e7c31a30 with an incorrect passing prose trailer. That prose gate did not pass. No execution, product or provider credit follows the assessment.

INT adopts an exact punctuation-only correction by the original review author, retaining all findings and limitations, then an actual passing tracked prose check and a normal forward commit. Preserve the failed gate and original commit rather than rewriting history. Subsequent dependent gate and commit operations must stop immediately on any failure. No source, test assertion or acceptance criterion changes. NextQ857.

## Q-S961-INT-857, own the two cross-route test output snapshots

Register under S96.1 F-X393. First fixed scoped CHECK stops101 before library build, catalogue or bodies with two own-test E0597 sites. Package get_part returns a borrowed byte slice, so clone copies the borrow and cannot survive the reopened Document used by each output collection loop. INT inspected both sites and adopts to_vec only at those two test snapshot collection points. Preserve identical byte comparisons and all other predicates. These snapshots are outside production observation windows and grant no Source, copy credit or production optimization permission.

No product or observer-prefix change, helper API, hidden production copy or semantic RED credit is authorized. Keep the original compiler records and separate inline recorder warnings. Freeze the exact correction, obtain affected independent source assessment and qualify the same first fixed batch. Dependent build and body stages remain unvisited until actual successful compilation. NextQ858.

## Q-S961-INT-858, require the exact prospective final-reopen error

Register under S96.1 F-X393 from the independent prospective final-reopen source assessment, one test-coverage defect and zero smells or nitpicks. The unapplied Document test tail checks only an entry-count message substring. INT adopts matching the existing Native Error::Opc wrapper and PackageLimitExceeded entry-count kind with limit0, together with its normal message, while retaining actual hook consumption, callback completion, full caller atomicity and subsequent success assertions.

Use only the existing private final-reopen hook and its established error. No new hook, accessor, error class, limit, allowance or Source authority is authorized. Correct and freeze the scratch proposal for affected independent source assessment. The test remains unapplied until F376 is integrated and retired and INT explicitly releases the Document carrier. Earlier errors or a missed hook remain unqualified. No runtime or final-reopen credit exists yet. NextQ859.

## Q-S961-INT-859, Q-S961-INT-860 and Q-S961-INT-861, qualify the three first fixed fixtures

Register under S96.1 F-X393 after independent first-fixed fixture contract pass1, three test qualification defects and zero smells or nitpicks. Corrected fixed2 CHECK and library build pass with nine actual catalogue members. Six bodies pass and three fail at distinct boundaries, without a new product cause established.

Q859 adopts only the existing full Error::Other message with invalid-template prefix for the R2 negative bounds assertion, plus an actual-error diagnostic. Keep every positive storage combination and parent/bounds assertion. The first raw/raw positive passed, while the remaining three combinations were unvisited. Do not change the helper or error constructor.

Q860 retains copied-note root scope. Use a root row value deliberately distinct from the body iteration values, preserving the row note expression as a scope discriminator. Require two distinct referenced imported copies and the retained original normal note, with actual IDs, root-evaluated values and save/reopen graph matching current policy. Do not require deletion of the original or equality of references with every normal note. Keep the actual missing-path failure and do not add iteration-scoped note evaluation.

Q861 records that the old aliased row package loads, but first legacy render refuses existing original/prepared owner correspondence before replay. No particular differing field or missing-section cause was observed. Derive an admitted positive from an actually authored four-row table and complete current serialized history, then preserve that real structure while adding qualified aliases and exact opaque row/sentinel payload. Retain all three routes, escaped values, output order, callbacks, unrelated member and exact cross-route output comparisons. Keep the original failed fixture/refusal. No guard, parser, source policy or compared output normalization is authorized. A further refusal remains unqualified and requires its own actual evidence.

Freeze these test-only corrections for affected independent review and actual qualification. All previously open owner, overlap, real-copy/error, final-reopen, F331, HLD, mutant, scoped and full microscope obligations remain. No full LOCAL, provider or final acceptance follows. NextQ862.

## Q-S961-INT-862, use the actual byte-vector glossary fixture field

Register under S96.1 F-X393 from independent remaining-tests source pass1, one test-source defect and zero smells or nitpicks before compilation. The new glossary opaque-child literal uses to_owned and supplies String, while CT_P.extra_xml requires an owned byte vector. INT adopts only converting that literal through as_bytes().to_vec(), preserving exact bytes, insertion position and every assertion. This is an explicit test fixture payload, not a production carrier copy or Source-origin grant.

Keep the old nine passing bodies and product/observer prefix exact. Freeze the correction for affected independent assessment, then qualify the three new bodies only under the actual compiler lease. No compile, runtime, overlap-stage, related-owner or LOCAL credit is inferred from source review. Remaining real-copy/error, final Document reopen, F331, HLD, mutant, scoped and full microscope obligations remain. NextQ863.

## Q-S961-INT-863 and Q-S961-INT-864, qualify actual overlap and glossary inputs

Register under S96.1 F-X393 after independent overlap/glossary fixture contract pass1, two qualification defects and zero smells or nitpicks. Actual remaining1 CHECK, build and catalogue pass, and the complete related-owner body passes. The two other bodies stop before their intended deciding stages.

Q863 retains the real Body parse/evaluate/replay route and selects the returned table_rows container, its actual single row item and that row's two genuine cell children. Corrupt only the second cell child in the cloned negative metadata. Preserve both actual cell premises, same-operation/source custody, exact overlap error and complete package/model atomicity. Do not change expected two cells to one, fabricate a healthy origin or award overlap credit to an earlier error. The first failure was the wrapper-level child assumption, before corruption or replay.

Q864 preserves the real glossary category and supplies its accepted AutoText gallery autoTxt through the existing public constructor. Require the selected gallery explicitly after reopen alongside all original name/category/part/ordinal, complete unchanged glossary bytes, opaque payload, literal expression, rendered body and no-glossary-callback assertions. No category removal, validation bypass, new glossary templating or weakened preservation is authorized. The original construction failure and unvisited stages remain preserved.

Freeze these test-only corrections for independent affected assessment, then run only the corrected cases under the actual compiler lease. No production/API/grammar or full LOCAL credit follows. Remaining final-reopen, real-copy/error, F331, HLD, mutant, scoped and full independent microscope obligations remain pending. NextQ865.

## Document test carrier release after F376 retirement

F376 is integrated at dc4a2766 and its clean worktree is retired after full evidence authentication. INT releases the existing Document test carrier to F393 only after its active unchanged-control batch ends and source guards are sealed. Apply only the exact independently reviewed Q858 final-reopen test tail, preserving the existing hook and all actual error/callback/atomicity predicates. No production constructor, hook, API or limit change is authorized. The original approved plan permits this existing carrier. The earlier template-only restriction protected F376 while active and no longer blocks this narrow test addition.

Keep the worker Base constructor code rather than copying the complete canonical Document file. Later integration must retain F376 constructor changes through normal source reconciliation. No other worker may write Document concurrently. Actual final-reopen qualification, full microscope and all LOCAL/final debt remain pending.

## Q-S961-INT-865, qualify the required A9 archive mismatch before any correction

Register under S96.1 F-X393 from independent A9 control assessment pass1. Four Document controls and two F331 integration controls pass. The copied-header/reference aggregate fails only row31 A9 Z1: whole saved-ZIP SHA suffix13b1e535 is expected while9e78bd05 is observed. The other69 rows and the non-digest row facts agree. No actual failed-row ZIP was exported and no product or preexisting cause is established. This remains an unpassed required control.

INT adopts one finite ordinary public fixture diagnostic in existing Template or released Document tests, not the F379-owned integration source. Preserve the exact authored header bookmark8/HdrMark, original section and range/REF input history, item values one/two and title TITLE. Capture one admitted frozen input ZIP/full SHA and actual public render Result/count/row facts/output ZIP. Qualify that identical input at claim Base6553701b and current fixed source with separate normal source/build receipts. Compare exact entry sets and every uncompressed payload byte/hash, including relationships, content types and properties, before archive encoding. Do not substitute different generated inputs, parsed summaries or guessed XML causes.

No expected digest or49 baseline change, broad70-row replay, extracted legacy controller/function execution, Source/role/grammar expansion or resource witness is authorized. If an unchanged-Base source swap is needed, preserve and restore the complete current source exactly, keep the same tree's exclusive target and obtain independent diagnostic source assessment plus an actual compiler lease first. No diagnostic or field result is inferred before execution. Full F393 LOCAL remains blocked by this control and the other named pending obligations. NextQ866.

## Q-S961-INT-867 and Q-S961-INT-868, close the replay failure and nested-owner coverage gaps

Register under S96.1 F-X393 from independent full microscope pass1, two required coverage defects, zero structural smells and zero nitpicks. No product logic defect was identified. INT adopts both findings without changing the approved public contract.

Q867 qualifies an actual ordinary namespace/import or real publication/parser producer failure at the changed replay boundary. Preserve admitted input, exact existing first error and ordering, complete caller package/model state and applicable disabled/enabled Result correspondence. Callback, foreign-operation finish and final reopen failures do not replace this discriminator. Keep all successful real-copy cases. A fixture that refuses before its intended producer remains unqualified. No new hook, quota, allowance, lower ledger observation or resource witness is authorized.

Q868 selects the existing admitted public nested-owner and known/opaque textbox controls named in the review. Confirm exact current-source membership and actual outcomes, retaining callback, namespace, raw payload, physical owner and reopened literal assertions. Supplement only if source inspection proves those controls do not traverse the changed branch. No unsupported textbox grammar becomes admitted.

Preserve Q865 as a separate unpassed archive control. The Q858 final-reopen body has actually passed in its own source-bound packet, which does not discharge Q867. Freeze any test remediation for independent affected review, obtain the actual compiler lease and record real results. Meaningful mutants, scoped verification, clean full microscope and all final riders remain pending. No LOCAL or provider completion follows this adoption. NextQ869.

## Q-S961-INT-865, adopt the authenticated local differential method and retain final control debt

INT adopts the ended independent runtime evidence assessment, zero new defects, smells and nitpicks. Both ordinary public diagnostic phases pass on the identical admitted input b01ea858. All11 uncompressed entry payloads and the complete6297-byte output archives are equal, full SHA9e78bd05688e5f4f30bba6f04fbb9754ee03f64d611068ff3503503d17faf58e. Both actual Results are Ok(2), and all seven worker files are restored exactly. This establishes the mismatch as preexisting relative to claim Base6553701b for this bounded witness, without identifying its historical cause.

Explicit local validation-method amendment: accept this independently authenticated same-input complete-package Base/current comparison as F393 differential-preservation evidence for the affected A9 row. Keep the original copied-header/reference aggregate FAILED, expected13b1e535 unchanged and all69 other matching rows recorded. The unavailable failed-row ZIP prevents claiming full byte identity with that historical artifact. This amendment supplies no passing aggregate, expected-value update,49-baseline change or final waiver.

Historical required-control remediation remains S96.1 debt under Q865 before final acceptance. It must identify the intended semantic/package protection and obtain independent review of any eventual correction. No F393 product repair is warranted by an absent Base/current delta. Q867/Q868, meaningful mutants, scoped verification and a clean implementation microscope still block full LOCAL and provider completion. All final rider debt remains. NextQ871.

## Q-S961-INT-865, retain the recovered historical witness and namespace-owner coordination

Independent historical ZIP evidence pass1 authenticates five retained6289-byte outputs with full SHA13b1e535179e6d93fc3f5824e03bb3abe5e6e8a991e8c6d92444bd2091173868. Compared with the current6297-byte diagnostic output, all11 entry names/order and ten payloads are exact. The only difference is word/document.xml: the same71-byte canonical w namespace declaration appears on each of two existing hyperlink starts. All other document bytes, actual expanded names, anchor values, shared header bytes, relationships and remaining members are equal. The expected value is supported by actual historical bytes and must not be dismissed as unexplained staleness.

INT adopts F355 as the existing namespace-owner coordination point for this concrete Q865 case. Its normal design lifecycle must explicitly cover the actual hyperlink start writer before repair, with a sole-plan consumer/acceptance amendment if needed after its full current contract is resumed. That amendment remains pending. First locate the actual insertion stage, writer role, emitted parent frame and generated versus producer-owned declaration provenance. Preserve Source bytes, standalone closure, local producer declarations, foreign/shadowed bindings and every unrelated byte. No opportunistic F393 stripping repair, historical execution or expected/49-baseline update is authorized.

The historical cause commit is not proved. The original aggregate remains FAILED and requires its own actual outcome after normal reviewed RED/GREEN remediation. The accepted F393-local Base/current differential method remains separately valid. Q865 stays final S96.1 debt and is not closed by routing. NextQ871.

## Q-S961-INT-871, correct the mutation recipe and state the actual validation methods

Register under S96.1 F-X393 from independent mutation contract/source pass1, one preparation-recipe defect, zero smells and zero nitpicks. M05 renames rendered_end while its capacity expression still uses that binding. INT adopts retaining the original binding and changing only the intended appended interior. Preserve the original40-member seal and every assertion. Seal the corrected literal patch/inverse/hash chain separately for affected independent review. No mutant has run and compilation failure receives no kill credit.

INT also adopts the review's finite validation-method reconciliation. M02 arbitrary hidden clone, M09 pure parser-copy elision, M11 pure publisher-copy elision and M13 raw invalidation remain explicitly HELD and uncredited. Their local preservation evidence is direct source correspondence: audit borrowed reads/moves and every changed consumer, unchanged independent parser/publisher copies and all three original raw invalidations. This method establishes source preservation, not runtime allocation absence, pure-copy refusal sensitivity, universal raw-branch unreachability or equivalence. M10 required-output and M12 Source-handoff outcomes cannot discharge those different obligations. Preserve these explicit limitations in LOCAL and final evidence, with the existing integrated regression/Source/error riders still due. No new counter, resource witness, forced None, allowance or public admission is authorized.

Separately adopt a genuine nonempty raw Vec before/after into_bytes pointer comparison in the existing R2 carrier. This qualifies its private move promise and gives M17 clone-return a distinct potential discriminator. It supplies no public Unscoped admission or arbitrary-transient-clone claim. Preserve all prior R2 assertions and successful cases, freeze the new test for independent affected assessment, then qualify baseline and the actual mutant under the compiler lease. Rebase and seal actual campaign recipes against the identified baseline without replacing prior seals.

The remaining non-held recipes are prospective until actual compiling semantic/work failures occur. M12 may survive and must retain its real outcome, with no equivalence inference. Every variant requires exact restoration, source/artifact binding and first reached assertion. This expressly replaces the former implication that one runtime campaign can discharge every listed pure-copy/invalidation class. Independent assessment of this method amendment, actual qualified campaign, scoped checks and a clean full microscope remain required before LOCAL. Q865 historical remediation and all final rider debt stay open. NextQ872.

## Q-S961-INT-872, attribute the extra representation work to the actual observation domain

Register under S96.1 F-X393 from independent M01 recipe qualification pass1, one observation-attribution defect, zero smells and zero nitpicks. Actual M01 builds and selects R1, then fails an earlier C01 Source-backing premise: its48-byte per-item input is attributed to the65-byte final carrier. Count1 qualification and later work assertions do not finish. Preserve this original result as UNQUALIFIED with no semantic/work kill credit and its19-member seal unchanged.

INT adopts the independently assessed data-only correction: change exactly the three attempt/repeat-result/finish-result observation indices from0 to1. This explicitly reuses an existing non-C01 Native carrier slot for this mutation. Historical site1 recorded final replay-block compose/from_source and was not uniquely C02. Preserve that history rather than relabelling old evidence. Real compose/repeat/finish, source/bytes, every baseline/test premise and the all-four-channel zero criterion remain exact. No counter, producer, Source grant or public admission changes.

Seal the corrected recipe/mapping separately, preserve the original source/failure, and obtain an explicit later compiler grant after the independent campaign restores baseline. The corrected run must qualify every original common premise before any deciding assertion receives credit. A different early failure or survivor remains uncredited. No mid-campaign repair or automatic kill inference is authorized. All remaining campaign/scoped/full-review and final obligations remain. NextQ873.

## Q-S961-INT-873 to Q-S961-INT-875, reconcile the strict lint gate without changing replay behavior

Register under S96.1 F-X393 from independent strict-Clippy disposition pass1: three gate defects, zero smells and zero nitpicks. The actual failed gate has five emissions at four unique locations. Q873 is the one inline-enum size lint emitted for library and tests. Q874 covers the shared borrowed-parser-scope invariant at both R1 and overlap sites. Q875 is the glossary body initializer. No product logic defect is established, and no dependent gate ran after Clippy101.

Q873: INT adopts retaining the two concrete inline variants and exactly one enum-local expect for clippy::large_enum_variant, with a reason that operation-produced Source stays inline to avoid a new heap allocation per replay carrier. Keep bytes and correspondence together. No Box, forwarding wrapper, padding, restored simultaneous carriers, module/crate allowance or unrelated lint exception is authorized. The old carrier already stored raw Vec plus optional inline Source. No measured historical size, zero movement cost, stack bound or speedup is inferred. Actual pinned strict Clippy must fulfill this exact expectation and pass every other lint. Unsupported or unfulfilled expectation stays failed, without broader suppression.

Q874: replace both explicit drops of borrowed parser tuples with lexical parse blocks returning the same parsed values. Preserve R1 parse logging/expect order, overlap unwrap, evaluation order, every source/byte snapshot, observation window, fixture, corruption, exact error and atomicity assertion. No helper, cleanup mechanism, new lifetime or Source is introduced.

Q875: initialize the same mutable CT_Body with sect_pr: None and remaining default fields. Preserve every later paragraph/opaque insertion, glossary identity/category/gallery, public route, formatter exclusion, byte and reopen assertion. Do not remove the required section state.

Freeze exact edits and inverses for affected independent review before rerunning gates. Preserve the failed nine-member packet. Runtime-inert annotation supplies no new behavior and does not itself invalidate unchanged mutation proof, while any semantic change would. The fresh baseline batch must include affected R1, overlap and glossary bodies, plus selected R2, namespace, callback and final-reopen restoration controls. Strict scoped checks, full clean microscope and all LOCAL/final debt remain. No allocation/funding investigation, new quota/API or runtime grant follows this design disposition. NextQ876.


## Current worker preparation, sprint-final-acceptance

The worker has implemented the approved private representation contract on claim Base6553701be3ff6fd3b01c220274be2ba806f0a7f2. The historical drafting, before-state and intermediate decision sections above remain historical evidence. Current local implementation and preparation supersede their pending or unclaimed descriptions. The plan remains approved, the shared feature remains in-progress, and integration and final acceptance are pending. Root decisions through Q875 are retained in full.

Fresh current-Base tests-only R1 baseline1 qualified actual semantic RED after all six disabled/enabled count0/1/8 premises. Fixed local regressions and preserved real producers passed. Final scoped2 passed strict rdocx Clippy with all targets and features, formatting, prose, adapter drift and diff checks. Its fresh default LIB catalogue and seven exact restoration controls passed: R1, strengthened R2, overlap, glossary, fx363 full callback identity, Q867 ordinary namespace first-error atomicity and Q858 final-reopen atomicity. The complete source and five HLD sections have independent full microscope2 with zero defects, zero smells and zero nitpicks. No unaffected passing test was rerun for preparation.

Evidence remains in baseline1, final-scoped2 and full-diff-freeze2 under .claude/scratch/F-X393-. Final seven-file freeze manifest is 4cc0662f6e0ffd534be0b97a60af7f9ec202845a9a7a27f8420fe97c03aaf018. Final scoped2 manifest is 1b32be4d6a8f174f069446e3378fbcb24e9b3dcb9f57db39646f8f76f51dce93. The final baseline executable is bound there by SHA256 1a4cc115a7f509cee9877bafac89d6ca243adddd412536acf0f8872672b8543d.

Mutation qualification preserves the original campaign and both follow-ups. Twelve distinct variants reached qualified deciding failures and every variant restored exact Source. M12 remains a survivor without equivalence credit. M02, M09, M11 and M13 remain HELD and uncredited under Q871's explicit source-correspondence method. Original M01's earlier unqualified failure and original M16's passing result remain intact. No runtime allocation-absence, pure-copy refusal sensitivity or universal public raw-route claim follows.

Q865's original historical aggregate remains FAILED with its expected13b digest unchanged. The adopted same-input Base/current all11-payload and whole-archive equality discharges only F393-local differential preservation. F355 namespace-owner remediation and the historical aggregate remain final sprint debt. The immutable49 baseline is unchanged and deferred to the final sprint gate.

Integration must apply only the Q858 test insertion in document.rs and preserve already integrated F376 constructor/context changes. Do not replace canonical document.rs with the worker beforeimage. F362 provider composition requires this integrated source as an ancestor of its consumer Base and its actual hard202/SAME-reader Arc/factory0 gates. No provider completion is recorded by this handoff.

Final checks remain pending: Word16.115 and schema, immutable49 hash harness and seven samples, full Native/Python/CLI/binding/typing/WASM union, F362 composition, F286/performance, authorized hosted CI, three-host SemVer/F321, Q865 historical aggregate remediation and full sprint verification/review/close. No external oracle, deterministic render baseline, final delivery status or successful final policy gate is inferred.


## Integrated local checkpoint, 2026-11-24

INT consumed source e3444efb and handoff7a0eb39f through the validated batch workflow and integrated at f513eacb4ff690dc60f888030fd5b578dd7eb8fe. The sole plan conflict was mechanical. Independent integration reconciliation reports zero defects, smells and nitpicks, with all16 canonical Q sections retained. Integrated template is the reviewed c7f44c27. Document cb4feadb adds only the exact63-line Q858 test to canonical79e54, preserving every F376 constructor/context byte. Applicable local proof is consumed by this source correspondence, without claiming a fresh merged-prefix Native run.

Run state is reviewed, shared delivery rows remain in-progress, and this plan remains approved. No provider completion, final acceptance or delivery ledger entry is recorded. Q865 historical control remediation, F362 composition and every named final rider remain due. The required post-reviewed policy suite actually ran256 tests in76.132 seconds, with seven existing environment errors, two skips and exit1. It is UNPASSED, with no broader process access or policy assertion change selected.

Root authenticated all1126 custody archive members and five outer manifest members before removing the clean worker without force and its exact finished temporary target. The worker branch remains retained at7a0eb39f. Final source/progress, raw failures, survivor/held limits and the actual final baseline artifact remain in canonical restart custody. The approximately9.5GiB measured target footprint was removed, without attributing exact physical reclaimed bytes. Retired worker/target paths must not be used as later evidence sources.


## Integrated LOCAL prefix completion, 2026-12-04

INT completes the genuine LOCAL dependency-prefix checkpoint at canonical producer7b360e357d38c671d5aca42fdb3db7a7adaac371. Integrationf513eacb and completed F33171b2 remain actual ancestors. The consumed handoff, original A1-A10/R1-R6 RED/GREEN, scoped2, source-correspondent replay/carrier/restoration and tests, five HLD intent updates, full microscope2 and clean incremental integration review remain applicable. Later F341/F407 public caller changes receive the separate focused current-prefix reconciliation below. No old run is relabelled as current execution.

Root24817 personally completed wait8fc430, outer0, and postauthenticateda1372d. One actual canonical default Native libtest BUILD and three exact catalogues precede three complete passing controls: related-owner output/reopen, ordinary namespace first-error/caller atomicity and final staged-reopen failure/caller atomicity. Actual3PASS0FAIL0ignored, no compiler errors or warnings, actual Cargo fresh=false. Build52.423333958seconds. All65 execution members,400 product/HLD inputs,7978 index entries,30 configuration inputs, actual tool/ENV/target/ancestor/status and original/copy artifact guards are exact. Final manifest10ca7564712ec0007b49a59af3fa39c81fcdb8c491d2af9e66468c8e9422e840. Evidence is .claude/scratch/F-X393-current-prefix3-preparation1-20261204/EXECUTION1.

Only local implementation/provider completion and owner clearing are selected. The plan stays approved until final delivery records. The twelve qualified mutation sensitivities, M12 survivor and four HELD classes retain their actual limits. Q865 historical aggregate remains FAILED with expected13b unchanged. F355 namespace-owner work, actual F362 composed gates, Word/schema/hash49/seven samples, installed/binding/WASM/resource/CI/SemVer and full sprint verification/review/close remain pending. No AS_BUILT or SPRINT_TRACKER entry, hash recording, push, tag or release follows. The required post-status suite actually ran256 tests in37.294seconds with seven existing environment errors, two skips and outer1, Root22273/wait55ffc1. Six unavailable process-check errors and one DNS error remain UNPASSED. No policy bypass, broader-access retry or new product failure is claimed. Log .claude/scratch/S96.1-F393-prefix-completion-policy-20261204.log retains the actual attempt.

## Adopted F395 composed-output boundary for the five F329 controls

INT adopts the exact five-case ruling in F-X329's `INT adopted F395 output reconciliation for five F329 controls`, supported by independent review `.claude/reviews/S96.1-Q865-F395-five-output-contract-reconciliation-codex-pass1-20261205.md`. F-X393's replay-storage implementation still owes exact output preservation relative to its own actual selected Base. Its historical source-bound comparison remains authoritative at that epoch. It does not undo the later separately approved F-X395 retained-frame writer policy. Only the enumerated paragraph namespace additions in those five complete current archives are accepted as composed lexical differences. Source/raw/expanded-name meaning, callbacks, old errors and resource contracts remain unchanged. A19 remains unqualified, and no current full pass, baseline rerecord or F-X355 implementation follows.

## A19 reference now qualifies the exact F395 composition extension

INT adopts the `INT adopted A19 extension of the qualified F395 output class` ruling in the sole F-X329 plan, independently assessed in `.claude/reviews/S96.1-Q865-A19-historical-F395-extension-codex-pass1-20261205.md`. Its genuine F-X331 source capture supplies the previously missing31946ffe reference. A19's same12-member package and exact1226-byte paragraph-namespace-only difference qualify the four current f7603707 rows under the same declared F-X395 policy. This expressly supersedes earlier A19-pending wording for this exact family. The independent current oracle candidate and actual whole70 outcome remain required. All historical failures, Source/raw/resource obligations, carried work and49 immutable baselines remain. No current whole pass, broad F-X355 implementation or final acceptance follows.
