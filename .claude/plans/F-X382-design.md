# F-X382, Preserve namespace context through copied comment serialization

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

Draft under `/run-sprint` and registered Q-S961-INT-125. Only this sole plan
is authored. Independent contract review and INT approval remain required.
No Source, runtime, compiler, status, policy or completion is supplied.

## Problem

Selected ordinary CT_Comment entries are cloned without their source comments
part's root namespace context at Native comments.rs:1252-1261. A fresh host
uses CT_Comments::new at :2348. A second context-losing seam at field.rs:6996-
7000 serializes each imported entry in another fresh CT_Comments and reparses
it, even with an empty numbering map. Lower comments.rs:35/:93 keeps root
attributes separately, and :253-266 emits only that root's own declarations.

Publication hyperlink planning at lower text.rs:30142 assumes an absent local
preferred prefix needs no declaration, without proving its enclosing binding.
The actual qualified relationship reader at :29690/:29712 requires a bound
Relationship namespace. Comment transfer and temporary writing can therefore
lose the typed relationship field or emit namespace-unproved output. This is
independent of bookmark-anchor policy, new H/F roster/maps or modern metadata.

Read the ENTIRE independent F348 escalation report
`.claude/reviews/F-X348-copied-fixture-escalation-pass-1.md`, SHA256
`0924072df9eeb5bd957262aecee587bcf7047f50518d3d155ce0304f44dda16f`.
Actual Base4 and Base5 were failed fixture qualifications. Base5 reached the
expected copied-comment labels/order but lacked a recognized qualified
Relationship ID. Its saved comment XML was not dumped. Literal attribute
removal, unbound spelling and the precise intermediate byte chain are UNKNOWN.
Both runs, root-only fixed138b8e25 and old233e17f2 afterimages, stay immutable.
They are neither canonical namespace RED nor F348 copied-anchor RED. This
plan uses source-supported scope, without accessing the live F348 worker.

## Spec reference

- HLD03 architecture, physical Source/owner lifetime and shared fragment importer near3295.
- HLD04 OPC, preserved unmodelled XML, qualified owning relationships and selected companion closure near2174-2224.
- HLD10 bindings:1840-1849 and :5203, General/Python fragment publication, owned graph and held-state atomicity.
- HLD12 testing, source/build/raw-byte provenance, internal composition versus SDK/Word/rendering qualification.
- HLD14 F-X382/Q-S961-INT-125, existing ordinary namespace-lifetime defect.
- WORKFLOW acceptance contracts, canonical design/risk routing and differential-testing composition.

## Approach

Repair existing Native comments.rs and existing lower comments.rs/text.rs,
with necessary existing field.rs temporary-serializer/test changes only.
No new module/file, public API/field, trait, generic, flag, parser, schema
framework, comment copier or relationship resolver. Existing namespace event,
attribute and emitted-scope mechanisms remain authoritative.

### Localize declarations at the actual entry transfer

At import_fragment_comments_staged's existing source_comment clone, before
pushing imported_comments, retain the actual source comments root namespace
declarations on that imported entry's existing extra_attributes. Use a bounded
private substantive helper in Native comments.rs:

`fn inherit_fragment_comment_namespace_declarations(comment: &mut CT_Comment, root_attributes: &[(String, String)])`.

It does not validate a new graph or add a fallible preflight. It copies ONLY
`xmlns` and `xmlns:prefix` declarations, in source root order, whose declaration
name is absent on the comment start. Comment-local declarations win, including
local default undeclaration. Descendant paragraph/hyperlink/raw declarations
remain where they are and override normally. Do not copy mc:Ignorable,
xml:lang, xml:space, arbitrary semantic root attributes or root extra children
onto an entry. Those remain actual source-part metadata, not entry properties.

An absent source default namespace is the empty default. If the comment has
no local default declaration, preserve that empty scope explicitly when the
entry moves, so an existing host default cannot capture unprefixed opaque
children. Skip implicit xml's reserved binding. Preserve original comment
attribute order and append only missing inherited declarations. Never overwrite
an existing destination root declaration or retarget a prefix globally.
Copy explicit inherited w/w14 declarations by that same missing-local rule,
without a special spelling-based exception. Existing fixed-prefix writer
validation still applies. All inherited bindings, including aliases and QName-
valued unknown-payload dependencies, remain available on the imported entry.
This is declaration closure, not a local-name or spelling-based relationship
interpretation. Duplicate/invalid declarations retain existing parser/writer
outcomes, with no new relaxed admission.

The source CT_Comments and unselected entries stay unchanged. The selected
entry's newly retained declaration attributes travel with its ordinary clone
through temporary CT_Comments::new, numbering edits and reparsing. The whole-
source selected clone used by fragment_comment_dependency_xml already retains
root attributes and needs no second closure or new Source read. Fresh authored
comments use their existing model/writer policy. Do not normalize every parsed
comment merely to repair transfer or change unrelated serialization.

The temporary field.rs:6996 serializer must still execute its actual existing
serialize/patch/reparse work for both empty and nonempty maps. Do not hide the
bug by skipping that path for an empty map. Any necessary refactor keeps its
actual Result, original map, count/metadata and error position. No second
parser/writer is added as provenance evidence.

### Actual emitted comment scope

At lower comments.rs:486 write_comment, construct the existing start with its
preserved attributes, then install the EXISTING emitted_binding_scope from
that actual start before writing its children. Keep the guard through raw
children, paragraphs and the matching close, restoring its parent on return,
Err or unwind. The part's existing emitted_root_binding_scope remains a real
root replacement. Comment scope overlays it, rather than replacing an unrelated
part or flattening descendant scopes. Actual paragraph/hyperlink scopes still
override their parents. Validate fixed w/w14 foreign bindings with the current
writer rules at comments.rs:527, preserving existing issue434 refusal controls.
Do not add a blanket root xmlns:r or manufacture a binding that was not emitted.

### Publication hyperlink planning and stable close names

Source-role safe_hyperlink_name planning and its existing explicit
source_context contract stay unchanged. Publication instead consults the
actual emitted scope overlaid by the hyperlink's own declarations. Use the
existing EmittedBindingSnapshot frame chain, with a bounded borrowed prefix
lookup in its existing implementation if needed, avoiding a new global table,
unmetered scope flattening or retaining borrowed strings past their owner.

For each generated Word or Relationship name:

1. If preferred w/r resolves to the required URI in that actual effective
   scope, use it without adding a declaration.
2. If preferred is absent, use it and emit the required local declaration.
3. If preferred is bound elsewhere, retain that binding and choose the first
   unoccupied existing fallback sequence rdocxW/rdocxW1 or rdocxR/rdocxR1,
   emitting its required declaration. Check actual inherited AND local names.
   An existing alias remains available to raw payload, while a generated
   preferred/fallback name need not borrow that alias's storage.

Retain the actual selected start plan until its matching end. Concretely,
change the private write_hyperlink_start_in result to
`Result<(RootBindingScope, GeneratedWordName<'a>)>` with the existing borrowed
hyperlink/source lifetimes made explicit. GeneratedWordName is already Copy.
Return its actual Word start plan, whose existing/preferred names borrow live
inputs or fixed literals, never a temporary snapshot's Vec. The caller keeps
the scope and plan together until close. Use that SAME plan for both
FieldXmlEmission::write_word_end_planned and ordinary end-QName rendering.
Do not recompute after the child has introduced its own declaration, which
could choose a different fallback and mismatch the closing tag.

Apply this substantive private return change to ALL actual consumers:
write_xml_content_mapped_in's mid-run and final close at text.rs:22490/:22786,
write_hyperlink_record at :29915 and write_empty_hyperlinks at :31204.
All preserved/collapsed zero-run records and nonempty run ranges must use it.
Do not leave hyperlink_qname/safe_hyperlink_prefix as a stale second choice
path where closing an already opened link. Preserve Source-role estimator
collapsed_hyperlink_source_total at :20010 and its existing source plan.
FieldXmlStart::planned_word and planned declaration/value/end emission stay
the actual charged producers. Relationship attributes remain qualified and
cannot inherit a default namespace as an attribute namespace.

## Consumer map

| Rule | Actual consumer/publisher | Context and evidence |
|---|---|---|
| Selected entry transfer | Native comments.rs:1207 import_fragment_comments_staged and :1187 fragment_comment_dependency_xml | Actual source root/entry, selected IDs and existing maps, General graph unchanged |
| Temporary numbering map | field.rs:6996 per-comment new root, serialize/patch/reparse | Empty/nonempty maps both retain inherited declarations, typed rel_id and unknown payload |
| Other fragment comment writes | field.rs:6374 note-ID patch, :6720 own relationships, :6840 selected serialization, :7568 style-map serialization and :8185 dependency closure | Whole models retain their actual root, no new discovery or allocation, qualified edits only |
| General import | Document::import_fragment(&mut self, &ContentLocation, &DocumentFragment, FragmentConflictPolicy) -> Result<()>, document.rs:40776 and field.rs:5615/:5843 | Actual candidate, existing full111/count/external/opaque policy, one public commit |
| Python insertion | Document.insert_document(other, *, at, policy=None) -> None, Py document.rs:14491 | Actual installed binding, bool/usize/location checks and held/fresh publication unchanged |
| Rich independent/combined/nested | mail_merge_rich, mail_merge_sections_rich and MailMergeRecord.regions through field.rs:5595 | Supported internal fragments, rich external refusal, each occurrence's own comments/relationships |
| Template Source and Bytes | template_import_repeated_blocks, document.rs:54121/:54152 | Real Some evaluation/input versus Bytes None, same-document source-owned policy and actual charged producers |
| Native final comments | document.rs:32682 ordinary write, :32940 dirty comments flush, :18077 set-story publication and :30345 opening | source_comments and actual source_model_comments[_from_read] remain real reads/writes, no guessed reader authority |
| Authored and modified comments | add_comment/add_comment_with_date/add_comment_on_text/reply, set-story publication and remove_comment in comments.rs | Existing root metadata, empty-part cleanup, paragraph IDs and graph/cardinality unchanged |
| Lower ordinary/scoped comments | CT_Comments::to_xml/write_xml_in, source_model_comments at lower document.rs:7080 and from-read :7174 | Both invoke the same writer with actual root/entry scope and existing admission/output lease |
| Shared paragraph/hyperlink writer | CT_P::to_xml/write_xml_core_in and write_xml_content_mapped_in, table, document/header/footer/note, content-control/revision/ruby/property paragraph publishers | Inspect all start/end record paths before changing shared planner, direct/empty/nonempty/retained record controls, actual scope restoration |

Lower table.rs, document.rs, content_control.rs, footnotes.rs, properties.rs and
text.rs call the shared paragraph core. Header/footer publication reaches the
same modeled body writers under its own emitted root. Source and Publication
roles, ordinary versus FieldXmlEmission, and nested versus standalone roots
are explicit test axes. No claim that comments are the planner's only consumer.
No new Python append, Native live-handle or CLI/WASM method is invented.

The actual public rich signatures are mail_merge_rich(&self, &MailMergeData,
Option<&mut dyn FnMut(&MailMergeFormatContext<'_>, &mut MailMergeFormattedText)
-> Result<()>>) -> Result<Vec<Document>> and mail_merge_sections_rich with
the same inputs -> Result<Document>. Records/regions use existing
MailMergeValue::Fragment(Vec<u8>). Actual template calls are
render_template(&mut self, &serde_json::Value) -> Result<usize>,
render_template_versioned with additional grammar_version:u32 -> Result<usize>,
and render_template_with_formatter with the existing
FnMut(&TemplateFormatContext<'_>, &mut MailMergeFormattedText) -> Result<()>
formatter -> Result<usize>. These existing signatures/defaults are unchanged.

## Behavior contracts and evidence

| State | Required behavior | Deciding witness |
|---|---|---|
| Root-only r or alias | Bound original Relationship id survives entry transfer and each temporary/final reparse, resolves through COMMENTS owner's actual .rels | Raw declarations, expanded attribute name/value and typed rel_id plus actual type/mode/target |
| Comment/paragraph/hyperlink local scope | Nearest declaration wins, local foreign r:id is never promoted by spelling | Root canonical with local foreign shadow and separate actual qualified alias, unknown foreign attribute exact |
| Host conflicting r/default | Source entry retains its own opaque/qualified meanings, old destination entries and relationships unchanged | Populated destination with distinct namespace/relationship sentinels |
| Generated names | Missing binding declares locally, occupied preferred/fallback names are not overwritten, start/end QName identical | Actual standalone/comment/body writer bytes, two occupied fallback suffixes and empty/nonempty records |
| Unknown entry payload | Declaration closure preserves lexical subtree bytes outside allowed attribute/namespace edits, order/multiplicity and expanded graph | Unknown namespace attributes/elements and QName-valued payload, aliases/local default undeclaration |
| Root semantic metadata | Original source root metadata survives source round-trip but is not copied wholesale to an entry/host | mc:Ignorable, producer root attr and unselected root child sentinels |
| Errors and resource | Existing first Result, checked budgets and actual producer errors remain, no partially published candidate | Competing old bookmark/relationship failure and real late refusal, source/package/model/IDs/revision/held snapshots |

Added emitted declarations and retained attribute bytes are real work. Their
allocation and writer growth use existing checked model admission, emitted-
scope retention and normalized-output reservations. Verify the existing
accounting covers the actual added copies before Source completion. If it
does not, extend that existing checked charge locally without increasing an
allowance or reclassifying bytes as original. No token/role/credit, quota,
exception reset or hidden free writer is selected. No extra parser/read is
inserted to certify current model ownership.

## Dependency readiness and preparation identities

Formal Depends on is none, as registered. This existing ordinary entry/writer
repair uses current callable seams and does not require F378's new roster,
F380 style allocator or F381 modern transport. Those remain separate owners.
F374's future Native routing is not needed to prove the current defect.
Shared files require exclusive scheduling and reauthentication, not an invented
formal edge. If a consumer later requires this actual completed contract as a
provider, INT must adopt that concrete edge and genuine LOCAL checkpoint before
claim. No provider completion or reverse F348 edge is inferred here.

| Input | SHA256 |
|---|---|
| Independent escalation | 0924072df9eeb5bd957262aecee587bcf7047f50518d3d155ce0304f44dda16f |
| Native comments.rs | 793ce2d3629ea24dcd0ad72ea5ebf0ce3e072c7bad998202e2fbecd584055daf |
| Native field.rs | a90eaa01477d64fbde3b6c4f7926a465adf8587fc89d97eecdcc7d2e7f8982d3 |
| Native document.rs | 6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87 |
| Lower comments.rs | ffaf152afb0f3d31ae17c2c760939999c26c562025362e54f5f36696cb0b09aa |
| Lower text.rs | 77b779b18603be968129a57f3a2323505a147ac854ee03e5beeb1c2b28c5a20f |

Reauthenticate actual claimed Base and acknowledged overlapping approved
contracts before Source. F348 currently owns separate worker tests only.
Do not access its live worker/target or rewrite its138/233 source/runtime
packets. Historical authentication is attributed to Root/reviewer, not repeated
here. Root handles any separate fixture isolation work.

## Acceptance criteria

| ID | Setup | Expected | Local proof | Final debt |
|---|---|---|---|---|
| A382-1 | Valid part-root-only Relationship binding and locally closed partner, full111 comment imported by current General | Actual qualified id/model/own relationship survives clone, temporary write+reparse and saved/reopen | G-ROOT/G-LOCAL, actual predecessor raw/model divergence and fixed GREEN | SDK/Word |
| A382-2 | Root aliases, comment/paragraph/hyperlink shadows, host conflict/default and foreign lookalikes | Actual scope preserved, generated names correctly bound, no foreign id promotion | G-ALIAS/G-SHADOW/G-FOREIGN/G-POPULATED and lower rows | Full namespace/schema union |
| A382-3 | Opaque selected entry payload plus root metadata/unselected sentinels | Entry payload/order/multiplicity preserved, only declarations localized, no root semantic attr copying | G-OPAQUE/U rows, raw and expanded graph | Native/application qualification |
| A382-4 | Empty and nonempty numbering maps, transitive/repeated comments | Same id/relationship semantics and real map effects, no skipped temp path or cascading IDs | G-EMPTYMAP/G-NUMMAP/G-REPEAT and actual intermediate bytes | Existing F318/F319/Source union |
| A382-5 | General/Python/rich and real template Some/None/legacy/grammar/formatter consumers | Same qualified semantics where policy agrees, unchanged caller refusals/first-copy/callback/count | Named24row Native aggregate and installed Python | Supported versions/typing/WASM |
| A382-6 | Standalone/body/table/header/footer/note/comment and empty/preserved/nonempty hyperlink writers | Shared planner obeys actual emitted scope and exact start/end plan, Source role unchanged | Lower aggregate10row membership, actual FieldXmlEmission and current source controls | Hash49/Source/resource union |
| A382-7 | Existing malformed/count/owned relationship first errors and late allocation/output refusal | Exact earlier first cause and complete atomicity, scope guards restore on success/Err/unwind | E-FIRST/E-LATE/U-HELD and lower restoration controls | Final safety/native union |
| A382-8 | Wrong closure/planner/map implementations | Meaningful named semantic failures, restored exact Source and clean review | Compiled mutants, scoped/HLD and independent microscope0D0S0N | Final integrated gates |

## Test matrix

Proposed existing Native document.rs aggregate selector:
`document::tests::f382_copied_comment_namespace_lifetime`. Exactly24named rows:

| Labels | Setup and deciding observation |
|---|---|
| G-ROOT, G-LOCAL | Identical qualified full111 donor graph, inherited comments-root r versus hyperlink-local r. Two links with literal labels/order, one relationship link and one internal anchor. Actual own rel id/type/mode/target, no anchor-policy change |
| G-ALIAS, G-SHADOW, G-FOREIGN | Root rr alias and r foreign, root r canonical/comment r foreign, paragraph and hyperlink local rebinding with a separate qualified alias. Qualified model id and foreign attrs remain distinct |
| G-OPAQUE, G-POPULATED | Unknown entry attrs/children/QName values and populated host with conflicting bindings/default plus unrelated comments/own edges. Source root metadata remains source metadata |
| G-EMPTYMAP, G-NUMMAP, G-REPEAT | Actual empty numeric map, actual nonidentity map from list-bearing selected source, repeated import with collisions. Verify the real temp serialize+patch+reparse and each copied owner |
| R-SEPARATE, R-SECTIONS, R-REGIONS | Same internal full111 fragment through2independent outputs,2combined records and2nested occurrences. Actual each-output owner/graph and unrelated template parts |
| T-SOME, T-NONE | Actual Source and Bytes selections through existing repeat method, real owning evaluation/context and Source results. Generic None is not a Source branch substitute |
| T-LEGACY0, T-LEGACY2, T-GRAMMAR1, T-FORMATTER | Actual public zero/two-copy and grammar1/formatter repeated behavior, no-op/source/callback/count and saved copied owner semantics |
| E-FIRST, E-LATE | Competing existing bookmark/relationship/count failure versus new namespace work, and real late checked allocation/output refusal after candidate progress. Exact first cause and state |
| U-HELD, U-UNRELATED, U-ABSENT | Owned Native source/state snapshots, unrelated destination/empty-selection no-op and absent comments part. Actual installed Python holds tested separately |

24rows are membership, not24processes. Freeze actual input bytes, owner-relative
relationships, setup/calls and literal expected semantics BEFORE product edits.
The nonempty map must actually be nonidentity, not a fixture name. Missing/
invalid/duplicate binding cases preserve existing source admission/refusal
policy and cannot substitute for the valid root-only positive.

Proposed lower existing comments.rs cfg(test) aggregate:
`comments::tests::f382_comment_namespace_publication_paths`,10named rows:
L-ROOT, L-LOCAL, L-ALIAS, L-SHADOW, L-FOREIGN, L-EMPTY, L-NONEMPTY,
L-PRESERVED, L-EMISSION, L-RESTORE. Subcases cover actual comments and the
shared paragraph publishers, missing/prebound/foreign preferred names, occupied
rdocxR/rdocxR1 and rdocxW/rdocxW1, mid-run/final/zero-run/preserved records,
standalone versus nested roots, ordinary versus Field emission, and scope
restoration on Err/unwind. Existing Source-role collapsed/retained estimates
and issue434 root/local foreign w/w14 refusal controls remain exact. Reuse
substantive fixture helpers in existing modules, not another test file/binary.

### Actual predecessor and byte witnesses

New tests-only predecessor qualification runs on the actual claimed canonical
Base, not F348's historical root-only afterimages. Independently prove the
source donor bytes and normalized donor model contain the qualified id and
correct comments-owner edge. Retain raw donor, selected input, actual generated
temporary before/after numbering bytes, final saved and reopened comments XML,
the typed rel_id and expanded-name graph at each reached boundary. Join all
witnesses to actual source/build/artifact/profile/row identity. No bytes are
asserted to have been captured in Base5.

If needed, a bounded cfg(test) row-gated recorder in existing field.rs may
retain ONLY the already produced temporary bytes immediately before patch and
before reparse. It is disabled before cloning on every other call, introduces
no production API/reader/writer and cannot be used as a performance measure.
Compare recorder-off/on same-input Result and state before adopting its rows.
Do not add an always-on diagnostic framework or infer intermediate bytes from
final model absence. Preserve any observer failure as a qualification failure.

The locally closed partner must actually pass its namespace premises. A valid
root-only row's failed qualified attribute/model/own-edge predicate after
successful public admission is semantic RED. Compile/setup/preflight errors or
an invalid donor are not RED. In the fixed rows, both partners must preserve
all graph/opaque/own-edge facts. Never remove id.is_some, use local-name lookup,
accept labels-only success or replace the root-only witness with local closure.

## Test plan

The single gate is **regression**.

| Timing | Bounded work | Required evidence |
|---|---|---|
| Tests-only Base | New10lower and24Native row memberships, root-only versus local partner | Actual setup/admission/byte/model/edge qualification and semantic RED, no inferred intermediate dump |
| Fixed local | Same exact rows plus affected current namespace/issue434/comment/fragment tests | Actual GREEN, saved/reopen and Source/profile/artifact bindings, no unexpected output delta |
| Installed local | Proposed test_fragment_comment_namespace_lifetime in existing test_core.py | Separately frozen Native-qualified public-compatible external-edge General companions for root/local/alias/shadow and late host through real insert_document, interpreter/extension identity, return None, exact owner/type/External/literal URL/full111/namespace proof, held/fresh success/refusal and late atomicity. Original internal-edge Native fixtures remain unchanged |
| Local sensitivity | Sequential actual compiled semantic mutants with exact restoration | Omit root-to-entry closure, overwrite local shadow, copy semantic root attrs, omit comment frame, assume preferred binding, ignore inherited fallback occupancy, recompute end after scope, skip temp map or strip owning relationship. Named deciding assertions, no compile/setup kills |
| Scoped | /verify --scoped F-X382, all HLD items/prose/adapters, independent microscope until0D0S0N | Actual earned checks, normal prepare/integrate, no review self-approval |
| Final union | Original Source/Field/resource/performance, schema SDK3.0.1 Office2019/2021 MaxErrors0, Word16.115, actual rendering where promised, supported Python/typing/WASM, hash49/seven samples, CI/SemVer/F286/full verify/review | No XML parse or same-consumer graph surrogate for application/native qualification |

No execution follows drafting. Later grants use Rust1.97.1, locked/offline/
jobs2, RUST_MIN_STACK8388608, exclusive per-tree target and bounded background
logs. Do not repeat whole suites per row. INT runs policy256tests/2skips after
actual status transitions. Preserve all failed evidence and clean only under
separate INT ownership.

## Rejected alternatives

- Add blanket xmlns:r to comments roots. It misses aliases/local shadows, source entry ownership and the separate temporary fresh-root seam.
- Copy all root attrs to entries. It changes semantic metadata ownership rather than closing namespaces.
- Localize every parsed comment globally. It alters unrelated reads/output instead of the actual transfer boundary.
- Only skip empty numbering-map serialization. Nonempty maps and other writers remain broken.
- Change rel_id parsing to a local-name lookup. Foreign ids would gain Relationship authority.
- Recompute hyperlink end names after opening. Newly introduced bindings can select another fallback.
- Fold the repair into F348 or credit its failed attempts as RED. The defect, source/caller and actually observed premises are distinct.

## HLD impact

- docs/hld/03-architecture.md: selected entry namespace lifetime and concrete owner/context.
- docs/hld/04-opc-and-packaging.md: declaration-only entry closure, actual emitted binding and qualified relationship preservation.
- docs/hld/10-bindings-spec.md: ordinary General/Python/rich/template preservation and unchanged first errors/publication.
- docs/hld/12-testing-strategy.md: raw intermediate/qualified-model/own-edge discriminator and shared writer start/end proof.
- docs/hld/14-development-backlog.md: current F382 intent/ownership and actual completion boundaries.

Implement these before verification/completion. No historical ledger rewrite.

## Risk routing

- Parser/serializer and XML relocation: HLD04/06, namespace-qualified physical owners, schema order, exact unknown payload and actual SDK/Word final gates.
- Shared semantic consumers/cached or held state: actual consumer inventory and same-input General/Python/rich/template output/publication plus shared paragraph writer controls.
- Compatibility/order/empty: exact old first errors, namespace shadow precedence, zero/one/many and explicit/inherited Source versus Publication roles.
- Public/PyO3 behavior: unchanged signatures, actual installed lifecycle and final supported versions/typing/WASM/SemVer/archive checks with binding test exclusions.
- Evidence/provider adoption: provenance-bound predecessor/fixed/mutants, independent review, current Base and no historical failed-fixture laundering.

No new public API, dependency, performance allowance, font or unit conversion.
Risk riders add obligations, never replace the local regression gate.

## Hash harness

All49baselines and seven samples are expected unchanged and must actually be
checked. Never re-record. Selected comment namespace declaration placement and
previously unbound generated names are an intentional preservation repair,
requiring a separately labelled reviewed behavioral commit with exact expected
output delta. Unknown harness delta blocks completion, not a baseline update.

## Implementation checklist

- [x] Independent contract review and explicit INT approval, current Base/ownership acknowledgment.
- [x] Freeze exact10lower/24Native and installed cases, actual predecessor premises/raw/model/own-edge evidence.
- [x] Localize declarations only at selected transfer, preserve temporary paths and actual root/local scope.
- [x] Use actual Publication bindings and stable paired start/end plans at every shared writer consumer, preserve Source role/budgets.
- [x] Fixed rows/installed lifecycle, meaningful restored mutants, scoped/HLD and independent0D0S0N microscope.
- [ ] INT integration and final sprint acceptance, retain all final oracle/resource/native obligations and immutable evidence.

## Open questions

| ID | Scope | INT recommendation and disposition |
|---|---|---|
| Q-S961-INT-125 | A382-1 through A382-8 | Adopt bounded declaration-only selected-entry closure plus actual emitted Publication scope and retained start/end plan. Preserve own relationships, root metadata ownership, Source/first errors and all failed F348 evidence. Registration adopts the finding/direction, this concrete draft still requires independent contract review and INT approval |

Current fixture admission, types/lifetimes, exact generated bytes, current
resource charges, runtime Results and consumer branch reachability are all
UNEXECUTED. Any contradictory actual source/fixture result requires explicit
same-owner revision, not weaker root-only/qualified-id acceptance. No provider
LOCAL or final completion follows this author's draft.

## INT contract approval

Under the standing user ruling, INT adopts Q-S961-INT-125 and approves this
contract after full plan closure and actual independent contract pass1
`f206911194231f7074a8318d1cfad6982024fe8ea06675c666ad834a92f630c1`,
0defects/0smells/0nitpicks. Reviewed preapproval plan SHA256 is
`5e4a50eafb9b4bd61c75e27242a5e0eed012662a5b44936aa625ea9cc7e1472f`.
The declaration-only transfer, actual emitted scope and retained paired names
remain the approved mechanism. Earlier draft statements describe preparation
time. No unresolved product choice remains. No numeric/public API addition is
selected. Existing lexical/schema/application and namespace distinctions,
Source budgets, first errors, consumer matrix and all final riders remain due.
Approval does not claim a Source fix, admitted predecessor RED, runtime GREEN,
provider completion or integration. Formal dependency is none. Shared source
writers must still be scheduled exclusively before claim and implementation.

## Current canonical preparation-pin reconciliation

Before claim, INT reauthenticated all five product inputs. Four retain the preparation identities above. Native field.rs is now958aff38fea1e45b471040595ab651126b5c42d4f57d03f225063f21bba68f76 after integrated F348 commit5e05f870. That commit's parent field bytes hash exactly the old preparation a90eaa01477d64fbde3b6c4f7926a465adf8587fc89d97eecdcc7d2e7f8982d3. Full production delta is confined to local_hyperlink_anchor and its reference collection/edit consumers, preserving qualified relationship-id anchor behavior. The F382 selected-comment transfer and temporary numbering serialize/patch/reparse seam remain unchanged. Preserve the integrated F348 anchor contract and its tests, with no new formal dependency, historical RED credit or live F348 access. The implementing owner must acknowledge this current Base delta before source work. F375 now integrated at d0b7eb56 changes separate table/test-core paths and releases their exclusive writer ownership.

## Q-S961-INT-810, construct genuine F382 template branch fixtures

Register under S96.1 F-X382. TemplateEvaluation fields are private to template.rs at :1005-1025, while promised T-SOME/T-NONE cases need genuine Source and Bytes evaluation paths. Existing template.rs tests near :5475 construct real with_template_word_inputs, lineage and scoped program state. INT authorizes one substantive cfg(test) fixture constructor in that existing file to use those actual construction paths and invoke the existing repeated-block method for both branches, returning real results for the document aggregate assertions. No production API/visibility, module/file, fake owner/context or generic framework is introduced. The production prefix stays unchanged. This extends only the approved test-carrier scope, with branch witnesses, original errors, recorder equivalence and final independent microscope still required. NextQ811.

## Bounded E-LATE implementation disposition

The original E-LATE local requirement remains due. INT permits one small deterministic in-process unit case through an existing checked output/allocation guard and a normal fixed-size document fixture. It must reach the real existing error after staged candidate namespace work and prove unchanged original package/model state. Use only the current owning consumer and existing test seam. No new failpoint, allocator hook, framework, resource-exhaustion experiment, external process/controller or old F358 funding/witness path is permitted, and no allowance increases. If the current consumer exposes no suitable bounded seam, retain the precise blocker and E-LATE as open. Callback or lower IO evidence cannot silently replace this Native criterion. Ordinary namespace fixture and implementation work continues independently.

## Q-S961-INT-811, close F382 late-guard test feasibility

Register under S96.1 F-X382. Bounded current-source inspection finds no Native-visible configuration seam for the lower checked output guard. General import constructs its candidate internally at document.rs:40776 onward, temporary comment serialization is internal at field.rs:6996 onward, and ID reservation precedes the entry clone at comments.rs:1222-1261. No cross-crate test hook, new API or oversized fixture is authorized. The original E-LATE checked-error, first-order and Native atomicity behavior remains required.

INT recommends assessing a composed proof using one actual existing small lower-unit checked-output failure on the same shared writer after entry namespace work, together with precise Native candidate/single-commit/unchanged-error propagation and actual public atomicity controls. Independent bounded source assessment must establish sufficiency before any validation-method amendment. Unrelated IO/callback evidence cannot silently substitute, and an insufficient route leaves E-LATE open. Ordinary remaining-case authoring continues, with no claim of final local acceptance or waived criterion. NextQ812.

## Q811 selected existing late-output refusal

INT selects the independently assessed fixed-prefix publication-refusal route for the original E-LATE output-refusal branch. Use one small host with alternate qualified Word prefix and preserved foreign preferred w or w14 binding, as admitted by the existing issue434 reader. Prove exact host load, unchanged save/retained source bytes and complete owner graph first. Import a normal qualified donor and require the exact existing InvalidValue during dirty host serialization after actual candidate entry/temp progress, before the sole live commit. Preserve every promised unchanged source/package/model/ID/revision/held-state assertion and competing first-error control. The assessment cites Native load/clean preservation, dirty flush and single-commit paths explicitly. No new hook/API, guard weakening or allocation-test credit follows. A baseline, initial-flush or preflight failure earns no E-LATE credit. Runtime qualification remains required before closing the row. This selects an existing Native namespace output guard rather than the unproved composed allocation route.

## Q-S961-INT-814, preserve current rich bookmark allocation in F382 fixtures

Register under S96.1 F-X382. Two newly authored rich-row assertions used sequential imported body names, overlooking the existing post-import remap. mail_merge_sections_rich remaps records after the first at field.rs:5260-5292, while expand_rich_body remaps each region occurrence at :5511-5532 through :7642 and the bookmark-start allocator at :15233-15244. INT adopts only the literal body-name arrays MailMerge1/MailMerge3 for R-SECTIONS and MailMerge2/MailMerge4 for R-REGIONS. Preserve all relationship anchors, qualified ids, owner edges, copy counts and original failure logs. The prior two rows have no namespace RED credit until their intended predicate is reached. Required aggregate rerun and final independent test review remain due. No allocator or publication policy changes. NextQ815.

## Q-S961-INT-819 and Q-S961-INT-820, complete F382 namespace discriminators

Register both under S96.1 F-X382. Q819 is the missing exact local-declaration assertion: document.rs:59345 creates G-SHADOW xmlns:r=urn:foreign, while :59194/:59241 verify links without directly requiring that retained declaration. INT adopts the exact selected comment extra_attributes assertion, preserving all original criteria.

Q820 is the lower name-availability coverage gap. L-ALIAS at comments.rs:679 always binds preferred r foreign, so it does not prove the absent-preferred branch. Add one genuine alias-only/no-r subcase within the same row, with qualified input/output id and the generated local r declaration. L-EMISSION at :841/:880 occupies R/R1 but not promised Word W/W1 names. Add those real inherited declarations and exact qualified rdocxW2 start/end assertions, retaining R2 and every existing control. No named membership, input promise or production policy is removed. Preserve narrow forward/inverse deltas and require affected execution, meaningful sensitivity and independent final review. NextQ821.

## Q-S961-INT-823 and Q-S961-INT-824, close F382 microscope coverage gaps

Register both under S96.1 F-X382. Independent full microscope pass1 bbd90ba68f8f240a48221527c2efa2e9f7089648f68dda756ba860196474762d reports two defects, zero smells and zero nitpicks. Q823 is the absent installed real late namespace publication refusal at test_core.py:25995. INT adopts the same small qualified Native late-host fixture through the installed public API, proving initial load and unchanged save first, precise late exception, unchanged package/model/comments/source and usable held Python handles. Preserve all four same-input nodes and current success, empty and TypeError controls. No callback or IO substitute.

Q824 is absent actual publisher coverage at lower comments.rs:621, :862 and :891 against A382-6. INT adopts finite subcases through existing standalone, body, table, header, footer and note publisher interfaces, or an exact source-backed mapping to existing tests that truly cover a context. Use actual enclosing declarations, qualified hyperlink, preferred/fallback collision and following sibling scope sentinel, checking expanded paired names and relationship id. Preserve the ten named memberships and current controls. No new carrier, public API or production change is authorized by this test finding. The ended review releases the source freeze for the sole F382 writer. Require affected execution, scoped verification and an independent successor review before preparation. Earlier first-source 24 Native and ten lower passes remain attributed to their actual producer, with later discriminators still pending. NextQ825.

## Q-S961-INT-829, qualify public-compatible F382 fixture companions

Register under S96.1 F-X382. Fresh wheel build passed, but all four installed nodes on each Python3.9/3.12 failed during constructor setup before insertion. Native fixtures deliberately use internal comment hyperlink targets, while Python eagerly observes story owners and requires External hyperlink edges. Independent public-fixture-qualification contract pass1 confirms the mismatch and the existing General external-edge path. These eight failures remain qualification failures, not namespace RED or successful late refusal.

INT adopts five ADDITIVE separately frozen Native-qualified public-compatible companions: four same full111 namespace topologies and one late host, with actual owner-local hyperlink edges using fixed literal external URLs. Preserve every original internal Native input, hash, target payload-part graph, all24 rows and rich external-refusal policy. Export distinct companion names without overwriting internal files. Change only the mode/target required for public admission and the inapplicable external payload-part read in companion assertions. Exact qualified id, actual comments owner, edge multiplicity/type/External/literal URL, raw/model equality, labels, anchors, namespace/opaque state, temporary import progress, source preservation and saved/reopened graph remain mandatory.

Native must actually qualify the companion donor load and General import, and the companion late host's clean load/save/full graph followed by precise late InvalidValue after candidate entry/temp progress and complete atomicity, before Python consumes those exact bytes. Keep four installed node identities and all Q823 held-handle/revision/comment/source/late XmlError assertions on both interpreters. No loader guard weakening, API, import flag, rich policy, baseline, historical input or acceptance waiver. Update the approved HLD12 local test description to distinguish preserved internal Native graphs from external public-compatible companion edges. The full prior plan is retained in canonical scratch F-X382-q829-plan-before-20261124.md. Unchanged product/binding bytes may retain the actual fresh wheel after exact applicability authentication. Test-only companion construction/export still requires actual affected Native and installed execution plus independent review. NextQ830.

## Q-S961-INT-830, simplify the existing test recorder type

Register under S96.1 F-X382. Strict all-target/all-feature Clippy reports type_complexity at field.rs:6 for the existing cfg(test) thread-local RefCell<Option<Vec<(Vec<u8>, Vec<u8>)>>> recorder, with two macro-expansion emissions from that one site. INT adopts one concrete test-only alias for the real before/after byte-buffer pair, retaining the same Vec storage, producer and consumers. No new generic, wrapper, API, module, lint suppression or production behavior. Preserve failed Clippy101 and exact repair/inverse evidence. Nine actual semantic mutant kills and exact source restorations remain attributed. Preparation waits for affected independent review, corrected scoped lint and applicable focused checks. NextQ831.

## Worker local checkpoint

Local implementation is ready for the sprint-final-acceptance preparation checkpoint. Actual qualified predecessor24/10, fixed Native24 and lower10, seven real shared publishers, five additive external public companions, installed four nodes on each Python3.9/3.12, nine compiled semantic mutants with exact restoration and twelve current controls are retained. The initial eight installed constructor failures remain unqualified historical observations. Independent full microscope1 findings were remediated and affected passes2/3/4 are zero defects, zero smells and zero nitpicks. Strict two-crate all-target/all-feature Clippy and formatting pass after Q830, with the original failed lint retained.

The plan stays approved and shared status stays in-progress for INT integration. Full /verify, required policy256 with its currently retained seven environment errors and two skips, SDK3.0.1 Office2019/2021 MaxErrors0, user Word16.115/F322/F320step10/F329W1W2, complete supported bindings/typing/WASM, original Source/Field/performance checks, immutable49hash/seven samples, final-source F286 NativeAll/PythonAll/RSS/timing in a quiet window, the authorized single hosted CI push and normal dispatch owner_compatibility=false, three-host SemVer, F321 version, sprint review and close remain pending. No final oracle is promoted from XML or scoped success.

## Final-gate template comment replay amendment (C1-S3, Q-S961-INT-3210, Q-S961-INT-3307, Q-S961-INT-3312)

Integrated commit `e0072ad89` aligns F-X382 template replay fixtures with the F-X407 retained-comment anchor contract and adds the bounded Q-S961-INT-3312 template-only policy: a top-level body `{% for %}` loop may carry a single `[1, 1, 0]` partial comment pair (`commentRangeStart` and `commentRangeEnd` with zero `commentReference` inside the loop) only when its matching original `[0, 0, 1]` `commentReference` survives outside the loop cut in an unchanged direct body paragraph. Commit `ffbd21310` (C1-S4) fixes `prove_template_fragment_comment_pair` in `crates/rdocx/src/field.rs` to filter `current_markers` by comment ID rather than matching the whole slice, and adds direct test coverage confirming that unrelated co-located comment markers on that outside reference paragraph do not spuriously reject the valid comment. Reflected in `docs/hld/03-architecture.md`, `docs/hld/04-opc-and-packaging.md` and `docs/hld/10-bindings-spec.md`.
