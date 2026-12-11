# F-X347, implementation microscope, pass 1

**Reviewer**: Codex /root/contract_337. I authored the earlier read-only revision2 design recommendation. Its HANDOVER records no Source, test, prototype, probe, compiler or semantic execution. I authored neither revision3 production/tests nor the formal implementation. This audits actual code against independently approved contract571bb1a7, not my own plan's independent design closure.
**Reviewed**: frozen work/f-x347-codex, actual Base287e143540b6dd79a2b48e00db222d4a1168db1c through Source8084e377de1555d42528516b4731681a4f2b862d, including tests-only783c3f2d. Complete four-file diff read:984insertions,10deletions. The committed range, not an empty working diff, defines this review.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

Only this canonical report is written. No worker, Source, test, HLD, plan, status, evidence, temporary file, Cargo, target, preparation or commit is changed. All code citations below refer to the frozen worker. No held worktree, retired prototype target or later365producer is used. Return ownership to INT after this report.

## Defects

None. 0 defects.

## Smells

None. 0 smells.

## Nitpicks

None. 0 nitpicks.

## Source and contract authentication

Read IMPLEMENTATION-HANDOVER.md first and authenticated its0d1e3567 hash. Read the complete483line approved contract, all8AIDs, independent design571bb1a7, progress, actual full patch and current index/receipts. Applicable workflow/design/microscope and generated adapters were consulted. Worker plan and APPROVED-CONTRACT.md are exact cacf70881b04dae621563a250605e3f1c36e623a8ef3f43d8a7285f46c6c7b0f.

Independently authenticated all231evidence files under manifest21c3617630df75453b1e94808c764b8af947dd913dca212e31c9d93130dd6108 and all358current compile inputs. Only settings.rs, the Native cfgtest and integration entrypoint differ from actual Base, with355other inputs exact. The complete F360integration prefix is byte-exact before the338line append. Native production is unchanged, with exactly one44line cfgtest. HLD10has the listed18line intent update, hash f501f569f9fda71af67e5403a1f16d6746f092f9debbf366cb29c82990732525. HEAD, clean worker status and all358inputs remain unchanged after audit/replays.

Actual Base includes340/342/360/364 and18F320expectations, not365. Actual Field eeb39aad and Native Base d7bb10a0 are preserved. Historical prototype Field88669238, observer/setup/lint/receipt corrections and retired target retain their own attribution. No later canonical/provider composition is silently credited to this worker.

## Mechanism and complete caller audit

Shipping changes only `crates/rdocx-oxml/src/settings.rs`. The private helper at:3225 and four root-event placements in rewrite_group_children:3293 and rewrite_child_in_raw:3404 are the full production diff. Followed every call through document variables, compatibility settings, all CompatibilityOption variants and all13modeled mailMerge members. The actual fresh producers are write_document_variables, write_compatibility_settings, write_toggle_setting and mail_merge_children, through the existing list/single-child parents.

No captured producer subtree, arbitrary source fragment or retained dataSource/headerSource/odso enters the helper. Identical declaration bytes are not origin. Both parent chains finish through the existing outer rewrite_ordered_child and ensure_fixed_word_prefix at:3673. Successful final root publication supplies w=Word or the established late error. Original scopes still select retained children. Only a group-local foreign w requires generated child closure. Missing original w alone, alias/default roots and decoded local Word bindings borrow unchanged, without hoisting a declaration or changing the group's QName/foreign mapping.

Both full splices retain original removal/repeated-group/schema-slot behavior. Their actual Start and Empty group branches compute the qualified fragment once, and every insertion uses that slice. Unselected raw children, original scope selection and sibling isolation are unchanged. The single-child removal-only Empty branch keeps its old behavior, and fresh missing groups use the established final-root guarantee.

The shadow path closes every fresh top-level wroot with the existing declaration helper, qualifying elements and wattributes together. Nested generated content inherits that binding. Raw BytesStart attribute payload is retained, not decoded and reconstructed. Current typed producers emit Empty roots. The direct Start/nested/private-conflict helper test is transport/fault coverage, not new public arbitrary-XML admission or sole shipping-mutant credit.

Empty/no-shadow paths borrow the original slice. The shadow path uses one generated-event pass and output buffer, initially sized to the known original length. Added lengths/projected growth are checked. Existing outer scans and allocation/error conventions remain. No Work, FieldXmlEmission, grant, Source API, role promotion, numerical quota, public surface, trait, module, file, crate, dependency or flag is added. No timing/RSS/OOM proof is inferred from finite fixtures.

## Acceptance and preservation

| A-ID | Actual inspected discriminator and limit |
|---|---|
| A1 | Kept/ProbeVar, empty/escaped UTF8 values, getters/reopen, repeated lists and public update/removal |
| A2 | All13modeled merge members/order, actual F340package graph/snapshot/reopen, preserved raw members and relationship-owned settings |
| A3 | All65CompatibilityOption variants in both Boolean states, remove/missing, compat compound keys and original module controls |
| A4 |64family/context/form rows, w/q/default roots/groups, local foreign/correct/missing w, decoded URI references and element/attribute assertions |
| A5 | Complete group start, opaque/foreign twins, comments/CDATA/PI/attributes, raw merge members, opaque part and inherited rshadow control |
| A6 | Both splices/group forms, multiple roots, empty/no-w borrowing, schema slots, later repeated groups and self-closing sibling scope |
| A7 |16normal/alternate settings-owner contexts, live/save/reopen, public root-refusal atomicity and once-only staged rollback |
| A8 | Retained no-op bytes, canonical/no-shadow behavior and all32old settings controls. Final49hash/external union pending |

Read all lower/public assertions, not only counts. The independent namespace observer expands references for tested URI spellings while production uses the existing decoded helper. Default namespaces do not qualify unprefixed attributes. Foreign same-local groups and retained lexical twins remain excluded. Reopen/event parsing is not complete schema or Word validation.

The Native cfgtest at `crates/rdocx/src/document.rs:58592` changes a private candidate before returning Err, then asserts one closure invocation and complete ZIP/model rollback. Public tests beginning at `crates/rdocx/tests/integration_test.rs:53058` cover getters/reopen, normal/alternate relationship-owned parts, opaque preservation and root-conflict rollback. The rshadow test first proves original graph admission, then asserts every retained/emitted r:id namespace, exact header/opaque bytes and foreign r:flag. That is inherited F340positive coverage, not a new rrepair.

## Actual independent immutable replays

Ran archived formal programs only, with nocapture, one test thread and stack8388608. Output was captured in memory. No evidence/temp/target writes or Cargo. Every executable hash matches its receipt before/after. Recorded semantic profiles use opt1with debug assertions/overflow checks, not performance qualification.

| Archived program/filter | Actual child and observation |
|---|---|
| Base lower ac83c567, fx347_ |101,1PASS3FAIL, all64case/130option observations reached. No helper-absence/API compile RED |
| Base public b0eb319a, fx347_ |101,1PASS1FAIL, actual first-owner shadow loses reopened qualification/values while no-shadow and inherited rcontrol remain positive |
| Restored lower34f786d9, fx347_ |0,5PASS |
| Restored public96bb63e9, fx347_ |0,2PASS, all16contexts |
| Restored Native d44c2e7d, fx347_settings_staging |0,1PASS, once-only success and mutation-then-Err rollback |
| All10fresh M1throughM10lower artifacts, fx347_ |Each101after recorded compiler0, each with a failed original lower producer-caller assertion |

Full restored artifact hashes are `34f786d94d4b0e15c1629d21dc34f1fd3a9f227fa722f8b142afb18c5af87fd0`, `96bb63e9e403a775e61ebadf27969a18d66acdde984f8ab62d65f423a82006fe` and `d44c2e7df5194b0359dda3aea9bca0f85b905b4732994ce22f05b335e75bc20b`. Actual in-memory output hashes for those three replays are `e96efdbffeace2d6f21406c671fd99e71e300e4cca3f81a84b71f251cd2e17de`, `b54b91c249b1e0e4cf5503309b55be1e1945e46bd1a9b43c326ab5dc9a4ef855` and `af1dd65d95d283635b35605d3286d41cc948ae87c0abf7fc913df433c32420ab`.

Read every full mutant shipping delta, source/build/artifact/outcome receipt, exact357unchanged inputs and358restoration. Independently replayed all10. Faults are wrong parent scope, skipped list/single closure, prefix-versus-URI, element-only qualification, first-only closure, overwritten group binding, redundant no-w closure, empty sibling scope leak and dropped retained child. M7fails actual group preservation, M8real no-shadow output, M9original-owner isolation. Every mutant fails at least one of the four original lower caller tests. No helper-only, impossible-fragment or compiler failure earns a kill. Rows after an early decisive assertion are not invented as full64row mutant executions.

## Consumed gates, not found and remaining debt

Authenticated guarded Base/fixed/restored outcomes for5existing Source controls: foreign rejection, generated/sticky roles, actual writer-source/copy ledger, related picture source and body/recursive-note/glossary source. AllPASS, with unchanged producer identities. I consumed these applicable executions and original33PASS3FAIL/current37PASS settings-module observations without impersonating a new execution.

Both affected crates' all-target/all-feature check and strict Clippy exit0 on exact final358Gold. Fmt/prose/adapters26/diff logs authenticate. The strict floor precedes mutants and applies after exact358restoration and unchanged HLD10. Fresh postcampaign lower/public/staging/Source execution is separately retained. No old full-manifest/prototype result becomes a current execution.

No finding was found in correctness, qualified OOXML/order, panic/error handling, unmodeled preservation, origin/caller closure, Source/resource boundary, transactional state, test discrimination, structure, API compatibility or contract/HLD conformance. Complete schema/Native/Word, integrated Source/resource union, installed Python/bindings/CLI/WASM, workspace/risk/hash49/hostedCI/three-hostSemVer/RSS/timing/fullverify/sprintreview/delivery remain pending. Never re-record49baselines.

This clean code verdict is not design reapproval, prepare, status completion or final acceptance. F347has no approved genuine LOCAL exception or F350edge. Reviewed integration retains in-progress until actual final acceptance unless INT separately approves a valid later gate. No later365composition is claimed. End the implementation microscope and return all ownership/control to INT, without remediation or target/executable hold.
