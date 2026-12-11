# F-X386, Preserve empty run property provenance through resolution

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

## Problem

Q-S961-INT-138 registers intake C17/B15. Historical Source2 actually qualifies six admitted comparison routes and twelve Accept/Reject branches. Its destination mismatch already exists immediately after resolution and persists after reopening. An empty diagnostic tuple is separate from an empty actual revision collection. No new current canonical run or repaired result is claimed.

Current comparison.rs is SHA256 `23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3`, revision.rs `7e1d4c0f86426f0f354bdbaf3664fa16905c4153d33a0f6d46d517208b9e731b`, and the consumed completed F291 plan `f1c1d146d9dbdf36c53d0a89acee44676edbfcb8fb30107db52f35213754e0c4`. The intake manifest remains `9e142b969797ff458049a31eeaff94e44fdf5ec3145b074e3a440df0a8126f17`, with corrected snapshot provenance in HANDOVER-ADDENDUM-1.

Root's `F386-SOURCE2-CANONICAL-PRODUCT-APPLICABILITY1.json` authenticates all 357 other compiler inputs by exact hash and size. Removing only Source2's 279-line diagnostic insertion reconstructs the entire current comparison.rs exactly. This establishes current product-source applicability for the historical characterization, not an actual new current run, current RED, executable reuse authority or feature acceptance. Reuse this exact evidence while applicable, rather than rerunning solely for changed metadata. Meaningful product/compiler-input changes require a fresh applicability decision and affected actual evidence.

The two causes are distinct. `comparison.rs:23811/:23849` republishes inserted properties through the original property shell. `:22217` serializes absent prior properties as the same empty prior rPr used for deliberately imported empty properties. `revision.rs:2637/:2715/:2927` cannot recover that lost preimage. F291's internal scalar regression at `comparison.rs:32973` keeps None distinct from Some(default). Raw imported self-closing rPr is present but projects to None. Neither blanket elision nor None/empty equality is permitted.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, comparison source-span patching and generated revisions near the attribute-free paragraph-property rule at :2102, and `Checked Word operation source ownership` at :2494.
- `docs/hld/10-bindings-spec.md`, all-story revision inspection at :3118, resolution at :3256, and comparison/default/ignore contracts at :3276 to :3315.
- `docs/hld/03-architecture.md`, the opening operation-local value and source authority rules at :7 to :21. A model equality witness grants no XML provenance.
- `docs/hld/12-testing-strategy.md`, `Test taxonomy` at :320, regression and round-trip categories and constructed fixtures, plus the existing sprint-wide native/installed qualification.
- `.claude/skills/differential-testing.md`, `Composition and discriminating fixtures` and `Compatibility facts and oracle provenance`.

## Approach

INT adopts the explicit property_source/Q183 compositor and Q184 selected consumer map, with Q189's coherent state grammar replacing the unshipped absence draft under the standing fix-all ruling. This is the approved design contract. Implementation and qualification remain pending. Keep one qualified attribute on the existing rPrChange and retain its required prior rPr payload. The source-backed producer fixes both current-shell publication and persisted prior absence. It preserves the existing revision kind/count/selection and does not route property-only changes through del/ins.

### Persisted grammar and compatibility decision

The sole expanded attribute is `{urn:rdocx:comparison:run-property-provenance:1}state`, with values `prior-absent`, `current-absent` or `current-self-closing` only. It maps one-to-one to the private enum below. Missing attribute means exact legacy behavior. Other namespace URIs, including unknown version URIs, remain opaque. Prefix spelling, an unprefixed local name and foreign lookalikes grant no source-state action. Unknown attributes remain preserved source. The former local name absence was an unshipped draft, not a second supported grammar. It is now an unrecognized opaque attribute, never a reader alias for state. No both value, two independent flags or guessed prior/current combination is supported.

The three real states are mutually exclusive in the source-correlated non-ignored modeled property-delta branch. prior-absent means original raw rPr absent and original model None, so a real delta requires edited model Some, which cannot be absent or self-closing. current-absent and current-self-closing each mean edited model None, so a real delta requires original Some and cannot also be prior-absent. The two current shapes are physically disjoint. Both raw absent, or absent versus self-closing with both models None, does not enter this modeled property-change branch. A stale or source-less derived model is not authority to manufacture a combination. The absence of any state is sufficient for a paired current root and raw-preserved present prior, including paired-empty Some(default).

The marker is a private serialized output extension, despite adding no public getter or API. INT explicitly accepts this output-format compatibility change for source-qualified generated revisions, with behavioral SemVer review due to F321. It is not a claim that arbitrary external editors preserve it. A well-formed owned imported envelope declares the same semantics as a generated envelope. It does not authenticate authorship. Byte-identical maliciously forged owned declarations cannot be distinguished without an external authenticity scheme, which is outside this story.

Example for a generated absent prior:

```xml
<w:rPrChange xmlns:rdocxPr="urn:rdocx:comparison:run-property-provenance:1"
 xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"
 mc:Ignorable="rdocxPr" rdocxPr:state="prior-absent"
 w:id="1" w:author="A" w:date="2026-01-01T00:00:00Z"><w:rPr/></w:rPrChange>
```

Use fresh collision-safe prefixes resolved against actual source/destination scope and retained subtree bindings. Declarations and the MC Ignorable token are local to the generated change, so selecting it removes only the new bookkeeping with the change. Retain existing MC tokens and opaque QName dependencies. Do not shadow an inherited binding used only in an opaque value. Preserve namespace relocation through the existing scoped/raw machinery. Prior payload and rPrChange stay in their existing qualified Word schema slots, with exactly one prior qualified rPr. Paragraph-mark properties are a separate parent domain and get no marker.

The official ECMA-376 Part3 fifth edition clauses 7.1/7.2 allow local Ignorable processing with declared prefixes, while clauses 9.2/9.4 allow an unaware processor to remove the ignored attribute. The exact official ZIP/PDF/text are retained in `F386-mce-primary1`. No PreserveAttributes guarantee is claimed or emitted. Existing `text.rs:775/:30916` QName dependency plumbing and `numbering.rs:304` Ignorable-merging precedent do not prove Word retention. Actual Word16.115 pending-redline open/save marker retention is a mandatory final gate. Losing the marker fails that gate. There is no author/date/id encoding, equality waiver or runtime-cache fallback.

### Definitive private callables and ownership

All callables remain in the existing comparison.rs/revision.rs files. No new module, file, trait, generic type, public model field or forwarding wrapper is introduced. Use these definitions consistently:

```rust
#[derive(Clone, Copy, PartialEq, Eq)]
pub(crate) enum RunPropertyState { PriorAbsent, CurrentAbsent, CurrentSelfClosing }

fn run_property_state(
    runs: [&CT_R; 2], sources: [&RunSource; 2],
) -> Result<Option<RunPropertyState>>;

fn run_property_change_xml(
    prior_xml: &str, property_state: Option<RunPropertyState>,
    metadata: &mut Metadata<'_>, parent: &NamespaceBindings,
) -> Result<String>;

fn compared_run_xml(
    original: &CT_R, edited: &CT_R,
    sources: [Option<&RunSource>; 2],
    selection: Option<RunSourceSelection<'_>>, location: &str,
    destination_parent: &NamespaceBindings,
    metadata: &mut Metadata<'_>, diagnostics: &mut Vec<ComparisonDiagnostic>,
) -> Result<String>;

fn compared_run_xml_impl(
    original: &CT_R, edited: &CT_R,
    sources: [Option<&RunSource>; 2], location: &str,
    destination_parent: &NamespaceBindings,
    metadata: &mut Metadata<'_>, diagnostics: &mut Vec<ComparisonDiagnostic>,
) -> Result<String>;

fn publish_run_source(
    original: &CT_R, content: &CT_R, generated: String,
    source: Option<&RunSource>, content_source: Option<&RunSource>,
    property_source: Option<&RunSource>,
    selection: Option<RunSourceSelection<'_>>,
    destination_parent: &NamespaceBindings, metadata: &Metadata<'_>,
) -> Result<String>;

fn compose_run_property_source(
    before: &str, generated_after: &str,
    original_raw: Option<&str>, edited_raw: Option<&str>,
    ids: &IdAllocator,
) -> Result<String>;

fn preserve_run_source(
    generated: &str, original_properties: &str,
    sources: [&RunSource; 2], property_source: &RunSource,
    content_run: &CT_R, selected_raw: &[(usize, usize, usize)],
    selected_typed: &[Option<TypedSourceSelection>],
    destination_parent: &NamespaceBindings, ids: &IdAllocator,
) -> Result<String>;

// On the existing Native XmlTree, used only for a selected revision:
fn selected_run_property_state(
    &self, change: usize, prior: Option<usize>,
) -> Result<Option<RunPropertyState>>;

fn render_self_closing_run_property_owner(
    &self, owner: usize, inner: &[u8],
    destination: &[(String, String)],
) -> Result<Vec<u8>>;
```

Generic IdAllocator.revision remains unchanged. The dedicated property-change writer allocates its normal ID and supplies the normal author/date. State None follows the existing unmarked writer path. The enum is Native private and imported into comparison.rs from revision.rs. Lower CT_Revision already retains raw_xml as serialization source, so its public model and typed prior payload need no new field. Source and Publication role output must preserve the attribute and all required bindings through existing retained-root emission and actual save/reopen.

The property_source argument is independent of the run shell and text content source, but is NOT wholesale raw current-property authority. It supplies actual edited property presence and source-correlated edited supported slots. None on publish_run_source keeps its existing selected shell/source behavior. The explicit Some(edited source) paths invoke the bounded compositor below. Original unsupported root attributes, opaque child slots, root QName and their namespace obligations remain original authority. Keep original prior raw property source independently for preserve_prior_property_sources. Current root restoration at `comparison.rs:14177` uses the original property root when one existed, never the complete edited raw root. Original text/root shell ownership remains unchanged. This Q183 split supersedes readiness3's incorrect whole-edited-root prescription.

### Producer admission and constructed values

Preserve early ignored-field, ignore_formatting and modeled-equality decisions at comparison.rs:20640 before new source admission. A real non-ignored property delta correlates both physical raw sources, requires at most one direct qualified rPr per side and records actual raw presence AND edited Start-versus-Empty event shape before unmodeled preservation. An imported self-closing shell is present even when its modeled Option is None. Original absent selects PriorAbsent. Otherwise edited absent selects CurrentAbsent. Otherwise actual edited Empty rPr selects CurrentSelfClosing. Both roots present with edited Start, including a paired empty/whitespace-only root, selects None. Check these facts against the real modeled delta and the mutual-exclusion proof above. Both absent or prior-absent plus edited self-closing cannot truthfully enter that branch. Missing or inconsistent physical source refuses atomically rather than guessing.

Public comparison prepares and reparses actual package inputs at `comparison.rs:1147/:3451`. Therefore the marker describes prepared raw XML, not a prior unpersisted model object. A constructed Some(default) is not absence evidence from serializer omission. Preserve `modeled_run_properties` and F291's internal scalar inequality. An internal source-less helper cannot issue a marker. Existing no-op/ignore branches need no new source admission. A future different generated emission contract would require explicit revision, not a hidden conversion of Some(default) to absence.

The outer publisher retains existing original-source cloning. Resolve and clone the additional edited RunSource only for an actual non-ignored modeled formatting delta. Granular cloned-owner callers pass their existing left/right physical source views, not model addresses. Retain all current selection and destination-parent arguments. No additional all-story parse, second source tree, reader omission, relaxed input quota or resource-budget increase is authorized. Byte work on the qualified changed source/property envelope and actual new marker bytes remains charged through existing checked emission.

Prepare existing prior XML before new provenance admission, then allocate the change and apply the existing unsupported-payload projection before composing current properties. For equal-content changes this is the existing preserve_unmodeled_run_properties policy, including original language extra attributes, revision_xml and positioned raw slots. Other modeled child fields retain their existing before/after writer policy. The compositor introduces no new classification that promotes an edited opaque payload to supported formatting. Existing unsupported-difference diagnostics retain their message, location, order and publication boundary.

When a required absent destination conflicts with original retained opaque children, root attributes or unrelated namespace obligations, explicitly refuse that absence operation atomically. This is restricted to an actual absence conflict. It does NOT refuse a compatible both-present delta with nonempty edited supported formatting just because the opaque sources differ. That case must succeed with edited supported formatting and original unsupported source. A demanded self-closing shape with surviving child payload is the separate Q189 contradiction below, not a broad opacity refusal. Never drop original unknown bytes or adopt edited unknown bytes to avoid composing the two authorities.

### Q183 bounded current-property composition

The existing original raw property shell is the base, not the edited whole raw shell. Perform this finite composition inside preserve_run_source, on the one already correlated physical run/property pair:

1. Extract original_raw from shell_source and edited_raw from property_source with the existing qualified direct-property/span checks. Original and edited scopes remain distinct, and at most one direct qualified rPr is admitted on each side. Keep these raw roots separate from generated_after and before. No additional story read is introduced.
2. The supported current-slot values come from the edited modeled run under the existing comparison/ignore projection, serialized through the current writer. generated_after has already received the existing original unsupported-payload projection. Do not feed edited_raw opaque children or root attributes into this modeled payload. The same rule applies to both paired inserted publications, which must apply that original unsupported projection to their inserted clone before producing generated_after, while keeping the original text-edit/content selections and ignore_formatting policy.
3. If original_raw exists, call patch_property_source(before, generated_after, Some(original_raw), ids). Its existing occurrence-keyed child replacements apply modeled deltas while preserving untouched source slots, root QName/attributes and original opaque children. Original unknown Word children remain through unchanged before/after slots, and foreign children retain the original opaque-slot handling. Because generated_after already carries original unsupported payload, this is not a merge with edited opaque data or an append of a second opaque subtree. Preserve original comments, PIs, separators and unrelated child order in the raw base. Changes within modeled children keep their existing writer/extra-attribute rules.
4. If original_raw is absent, the original unsupported contribution is empty. Use the qualified generated_after after that same original-policy projection, not the complete edited raw shell. Edited unknown root attributes, opaque children and their solely opaque QName dependencies are not adopted. Generate a current rPr only for edited actual presence, edited supported values or the required change carrier. A physically present empty edited owner stays present. Preserve its freshly parsed None versus Some(empty) target requirement separately from absence, without claiming that serializer omission proves it. For a pending change Q189 persists CurrentSelfClosing when needed, while a paired current root uses no shape marker. An immediate paired insertion needs no property-state marker and directly emits the admitted changed-property shape.
5. edited_raw decides actual desired presence. When it is absent, omit a current owner only when no change carrier or original retained payload remains. A temporary CurrentAbsent carrier may hold only its one change and insignificant separator whitespace. If original retained source would force a permanent shell, this is the specific absence conflict above. When edited_raw is present, do not remove the current shell merely because generated modeled bytes are empty. Both-present source roots with differing opaque attributes/children remain compatible, using the original root and original opaque slots. No new broad refusal is added.
6. Restore the current extracted root against the original raw property's own scoped/raw origin and original namespace context whenever original_raw exists, using the existing checked displacement/root restoration. Do not restore it against property_source's edited root. When original_raw is absent there is no original root to restore: use a generated qualified Word root closed for the retained supported/generated dependencies. Copy no complete edited opening or unused edited opaque declarations. Required actual edited empty presence/form must be represented deliberately, not dropped by an empty writer. Existing original run-root attributes and content roles remain unchanged.
7. Restore the prior payload separately with preserve_prior_property_sources using original_raw. This replaces the prior rPr snapshot only and must not overwrite the composed current root/slots. If original_raw is absent, retain the existing required empty prior placeholder plus admitted PriorAbsent declaration. Never move current edited opaque payload into the prior or vice versa. Preserve namespaces inherited only through the original prior source when relocated.
8. Verify final current/prior output after both composition and prior restoration before publication. New absence-conflict checks do not bypass existing extraction/writer/source errors. For a successful both-present mixed case, return the existing formatting-diff diagnostic when the old unmodeled predicate detects it. Do not manufacture a new diagnostic for a raw-only root attribute difference that the old predicate does not report. Refusal produces no successful diagnostic tuple and preserves immediate-input state.

For the literal mixed discriminator, use original bold plus x:stamp="left" and x:opaque="left" payload under urn:left, edited italic plus different y:stamp/y:opaque under urn:right, same text A, both qualified rPr present. Pending current is italic with the ORIGINAL root attribute, original opaque subtree and their exact bindings. Its prior is the ORIGINAL bold shell with the same original unsupported bytes. Accept produces italic plus original unsupported bytes. Reject produces bold plus original unsupported bytes. These are literal policy-projected destinations, not the edited opaque input. The existing formatting-diff diagnostic is present for the differing opaque child, with its old location/order. No y:opaque or edited root stamp enters current or prior. Untouched neighbors stay literal. Run the same source split at both paired insertion publications and the two granular cloned-owner routes.

The absence/presence contrasts remain independent: original absent -> edited present with opaque differences uses original unsupported-empty contribution and the edited supported values/presence, while original opaque-present -> edited absent keeps the explicit atomic absence-conflict refusal. Original pure-present -> edited absent stays the ordinary success candidate. Compatible both-present nonempty supported formatting plus opaque differences must never be routed to that absence refusal. Q189 separately refuses a self-closing shape contradicted by surviving child payload. Repeat pending/reopened and both resolved/reopened assertions for each admitted case and verify the exact existing diagnostic/refusal priority.

### Q189 persisted current empty form and prior-shape proof

Q189 closes the actual information loss rather than normalizing it. A pending rPrChange necessarily makes its current rPr a Start/End container. CurrentSelfClosing persists the edited Empty-element intent across pending save/reopen, so Accept can emit a real Empty element. CurrentAbsent instead removes the owner. A paired empty current root requires no marker and remains paired after removal of its change. These yield respectively raw true/model None, raw false/model None, and raw true/model Some(default). This is a source fact plus explicit persisted representation, not an operation-local guess.

No additional prior-self-closing state is needed for the qualified full Reject path. preserve_prior_property_sources at comparison.rs:13300 copies the ORIGINAL RAW prior rPr into rPrChange, including its self-closing or paired shape, attributes, children and namespace dependencies. revision.rs:2905 renders that actual prior. append_children_to_element at :3694 returns the exact rendered element when retained bytes are empty, so it does not expand an empty prior merely because the owner was paired. Actual Source2 R-empty Reject already passes raw-presence/model, reopened and repeat checks in the retained six-case characterization. This proves the bounded self-closing prior route, not unexecuted paired-empty variants. Paired prior restoration follows the same raw source mechanism and needs its own actual control. An original absent prior has no such raw shape, which is why PriorAbsent remains necessary.

A retained unselected change/marker is real remaining output, never an instruction to erase it to restore an empty shape. Legacy unmarked partial-resolution semantics remain unchanged. An owned state that demands absence or self-closing while contradictory current payload/retained output remains refuses atomically after old descendant/retained errors. The qualified simple R-empty full Reject has no such remainder. No extra prior flag is invented to override a contradictory partial result or claim a non-parent source identity.

CurrentSelfClosing's producer postcondition is stricter about children but NOT about preserved root attributes. The Q183 composed current root may retain original attributes, its actual QName and namespace/QName-value bindings, since these survive on an Empty element. It must have no meaningful non-change child: original opaque child, comment, PI, CDATA or retained revision cannot be deleted to make this state true. A conflicting retained child causes a specific source-shape refusal, including when both raw roots exist. That is distinct from a broad both-present opacity refusal. Nonempty edited supported formatting plus differing opaque payload still succeeds under Q183. Root-attribute-only mixed cases can self-close with the original attributes retained.

The compositor must also implement the two immediate non-pending shapes at both paired insertion publications. If edited raw is absent and no change/retained obligation remains, emit no rPr. If edited raw is Empty and composed children are empty apart from ordinary separator whitespace, emit a real Empty rPr preserving the Q183 original root attributes/QName/bindings. If edited raw is Start and its supported empty value is Some(default), preserve/create a paired rPr even if the modeled writer emits zero bytes. Expand only the changed property root's element shape as necessary, retaining the original source root attributes and bindings. Do not reinterpret Some(default) as absence. Contradictory original opaque children stay preserved or cause the explicit shape refusal, never disappear.

For changed property composition the literal serialization contract is Q183 original unsupported/root source plus edited supported slots, edited physical presence and the required Empty-versus-paired projection. It is NOT an added promise to copy all edited lexical separator whitespace. Untouched source buffers remain byte preserved. Changed-property separator whitespace may follow the existing writer/source patch composite. Meaningful unknown nodes, attributes and QName dependencies remain preserved and cannot be labelled insignificant whitespace.

### Complete publisher policy

Every location below refers to the pinned current comparison.rs. None retains its actual existing shell property source. A1/A2/A4/A8 cover changed current-property publication, A3/A4/A6 cover unchanged caller roles, and A5/A9/A10 cover admission/refusal.

| Existing call | property_source and policy |
|---|---|
| :15262, :15961, :18183, :20370 | None, deleted original shell. |
| :15283, :18204 | None, inserted edited shell already supplied as its original argument. |
| :15928, :20337 | None, granular Preserve left source. |
| :16010, :20401 | None, actual granular Insert policy_shell, retaining ignore-formatting projection. |
| :18768 | Direct preserve call passes its existing source again as property_source. Whole paragraph child staging keeps its owner. |
| :19119, :20541 | None, marked control run's own existing shell. |
| :20017 | None, original retained control run. No support expansion. |
| :20621 | Some(edited source) supplies presence/supported-slot correlation only for a real non-ignored property delta. The Q183 compositor retains original unsupported/current root and original prior separately. Equality/ignore paths keep None. |
| :23811, :23849 | Some(right_source) supplies presence/supported-slot correlation to Q183 composition for both non-ignored inserted publications. Apply original unsupported projection before generated_after in BOTH calls, before projected equality and final wrapping. Ignore-formatting keeps None/original policy. |
| :23822, :23859 | None, projected original and deleted original respectively. |

All compared_run_xml callers retain their existing selection/parent arguments. At :15230/:15467/:18155/:19998, pass [None, None] and resolve actual original/edited metadata owners before mutable metadata use. At :15938/:20347, explicitly pass the already available left_source/right_source for granular clones. At :23767 pass the existing sources array. Its virtual Field branch keeps compare_field_xml behavior and receives no physical-run marker. The paragraph-mark run_property_xml use at :18481 stays unchanged. Existing direct low-level source-free tests retain identity-sensitive behavior and do not become public absence proof.

### Selected-only resolution and first errors

Do not decode the extension in revision_metadata or change open/list/save behavior merely because an unselected imported value exists. The current metadata scanner skips non-Word values at `revision.rs:3836`. The selected helper reads only the actual selected opening and scope. It recognizes only the exact v1 expanded attribute, admits the three exact state values and refuses owned malformed values, including old prior/current aliases, duplicates, wrong placement or ambiguous direct property-change lineage. Other namespace/version is opaque legacy. Invalid owned envelope errors use the existing Error::Other family and staged atomic publication boundary, without a public diagnostic/API addition.

The admitted state marker sits on a modeled qualified rPrChange, directly in a qualified rPr directly in a physical qualified run. It is the sole direct rPrChange of that owner. Paragraph-mark properties, prior snapshot properties, opaque/wrong-namespace owners and competing property-change lineage cannot authorize elision. A selected owned v1 state attribute on another revision kind is malformed and refuses after its old checks. Do not recursively validate an unrelated opaque subtree or unselected revision.

Add only `accepted_run_property_states: HashMap<usize, RunPropertyState>` to the existing operation-local RenderState, initialized in its two current constructors at revision.rs:608/:1076. It records the current owner index and CurrentAbsent or CurrentSelfClosing after successful selected admission, and is discarded with the operation. PriorAbsent has no current-owner action to store. The one-state-per-owner envelope prevents conflicting map entries. This is an ephemeral action map derived from persisted source, not persistent provenance or a source authority.

1. Keep staged preparation, footnote/source checks, parse and semantic selection unchanged. Existing errors precede new extension checks.
2. Accept selected property change keeps prior_property first at `revision.rs:2638`, then calls selected_run_property_state with Some(prior). Validate the owned envelope. Record CurrentAbsent or CurrentSelfClosing owner only when state is not discarded, then remove the selected change as today. PriorAbsent Accept performs no new current-owner action. Discarded selected envelopes still validate, without leaving another owner's cleanup mark.
3. Accept owner keeps existing inner rendering and errors at :2717. After old rendering/error work succeeds, consult accepted_run_property_states. CurrentAbsent may remove the owner only if final inner has no meaningful bytes/unselected revision and no original attribute or opaque namespace obligation would be discarded. CurrentSelfClosing instead calls render_self_closing_run_property_owner on that same resolved inner and destination. It requires inner to contain only ordinary ASCII separator whitespace, so no opaque child or retained change is erased. It obtains the existing current owner's raw opening with the existing relocation namespace declarations, preserves its exact QName/attributes and namespace dependencies, and changes only the final Start delimiter to the Empty delimiter, without writing the old close or inner separators. Root attributes and declarations are allowed and retained for this action. A malformed opening or meaningful remainder refuses. Do not run the generic empty-property-shell elision before this owned state action and accidentally turn CurrentSelfClosing into absence. The existing old error-producing work still precedes the new shape/refusal decision. Unmarked paired owners retain their Start/End output and legacy behavior.
4. Reject owner keeps selected_property_changes and all prior checks at :2578/:2871, selected descendant validation, leaf-transport refusal, prior rendering, namespace handling, legacy mark markers and retained-child computation at :2582/:2905. Only then validate selected provenance, before any successful output or empty-owner return. Existing first selected prior remains authority. Never OR absence flags across selected changes.
5. Multiple selected/direct rPrChanges plus a selected owned marker refuse as an ambiguous envelope after those old checks. No owned marker retains legacy multi-change behavior. A retained unselected revision cannot be dropped to satisfy an absence or self-closing state.
6. Reject PriorAbsent may omit the owner only with its pure empty prior placeholder, empty retained output and no unknown current root attributes/opaque state that would be newly discarded. Explicitly inspect actual source conflicts because the old retained-rPr helper at :3080 skips ordinary and opaque current children during replacement. A conflict refuses. Reject CurrentAbsent and CurrentSelfClosing retain existing original raw prior replacement after marker consistency checks, without generic empty elision or new prior normalization. Neither changes an original self-closing or paired prior when retained output is empty.
7. Selected non-property and other-property revision branches retain all existing rendering/descendant/prior errors, then call the same selected helper just before successful return, with None for non-property kinds. An owned state on a wrong-kind marker refuses. Missing/foreign marker keeps the old result. No new parser failure for merely unselected owned malformed content.
8. Q184's separate direct numbering-owner path is render_rejected_numbering_owner at revision.rs:2963. It consumes selected markers itself instead of rendering each marker's own element. Preserve its existing resolved insertion and validate_selected_descendants for every selected marker, namespace preparation and render_retained_owner_children, with their exact first-error priority. After retained output is successfully computed at :2981, call selected_run_property_state(marker, None) ON EACH ORIGINAL SELECTED MARKER, in the source order received from selected_owner_markers. Retain that borrowed input order before the current HashSet conversion instead of inventing a new sort/error order. Run this validation before the retained.is_empty return at :2983 and before constructing/returning the nonempty owner at :2986. No selection recursion or child-only validation substitutes for validating the marker itself. Only modeled direct numPr ins markers removed by Reject use this direct numbering-owner branch. Direct qualified numPr/del is opaque under the unchanged grammar and is not semantically selected. Both resolution directions must preserve that actually admitted opaque source with zero selected revisions, without eager owned-state validation. Existing modeled del consumers in their other supported contexts retain their normal selection and validation. Selected owned provenance on a numbering marker therefore refuses as wrong placement. Unselected markers, plain unmarked markers and foreign/unknown-version attributes keep their old behavior. An existing descendant or retained-child error still wins before the new owned-marker error.

This policy preserves original checked readers, Field construction/allocation effects, namespace and child-order checks, source-first errors and all package/model/held-state publication boundaries. Implementation requires a separate claim and its applicable gates.

## Consumer map

| Rule | Entry points and outputs | Provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Generate tracked properties | `Document::compare` and `compare_with_options`, comparison.rs:1128/:1138 | Source-qualified run-property publication and existing staged destination checks | Both inputs, redline, retained input and staged resolutions |
| Resolve properties | `Document::accept_all`, `reject_all`, author/date/id selectors, revision.rs:507 to :555 | Existing source revision traversal and property owner renderers | Live result, saved package and reopened result |
| Observe actual revisions | `Document::story_revisions`, document.rs:42460 | All-story source snapshots, not main-body-only borrowed revisions | Before/after resolution and second compare |
| Python | Existing `Document.compare`, `revisions`, `accept_all`, `reject_all` and applicable selectors | `_rdocx.pyi:1223/:1539`, document.rs:17312/:17336, native provider plus binding authority | Installed public calls, saved/reopened and held unaffected input |
| CLI | Existing `compare`, `revision list`, `revision accept` and `revision reject` | main.rs:308/:648/:661 and existing command implementations | Real files, JSON revision output and both destination packages |
| WASM and rendering | Existing load/save and accepted-view consumers only | No comparison or resolution API addition | Final preservation/build and affected accepted-view checks |

## Behavior contracts and evidence

No public signature changes. Native compare remains `compare(&mut self, &Document, &str, &str) -> Result<Vec<ComparisonDiagnostic>>` or compare_with_options with &ComparisonOptions. Resolution remains Result<usize> with all/author/date/id selectors. Shared IDs select each matching placement, authors remain case-sensitive and date bounds inclusive. Zero selected changes returns zero and preserves unselected source. Python comparison keeps its diagnostic tuple, keyword-only granularity default run, false ignore defaults and optional ignored-story sequence. Python resolution returns integer counts through its existing counted mutation/handle authority. CLI spelling, selectors and JSON/output formats stay unchanged. WASM only consumes its existing load/save surface. Numeric units, rounding and new collection defaults are inapplicable.

| Source state | Read and untouched preservation | Selected resolution / publication | Evidence |
|---|---|---|---|
| Literal absent direct rPr | Raw absence correlated to actual prepared owner | Only admitted PriorAbsent/CurrentAbsent declaration permits its corresponding absence | A1/A2/A7/A9 |
| Imported self-closing empty rPr | Raw present, model None under existing lower parser | Remains raw present/model None. CurrentSelfClosing preserves this shape after pending Accept, original raw prior preserves it on full Reject. No absence inferred from None | A3/A4 |
| Imported paired or whitespace-empty rPr | Preserve untouched source bytes and Some(default) projection, changed output follows the Q183 source composite | No blanket empty removal or self-closing conversion. Pending actual fixtures | A3/A4/A7 |
| Attributed/opaque/namespace property shell | Preserve exact qualified bytes and neighbors | Existing compatible supported delta or explicit atomic absence conflict refusal | A4/A5/A10 |
| Generated owned v1 change | Required prior rPr, existing kind/count/ID/author/date, local MC envelope | prior-absent/current-absent/current-self-closing only, selected-only validation and corresponding remove/self-close/retain action | A1/A2/A6/A9 |
| Unmarked legacy or foreign/unknown-version marker | Read, list, save and retain as existing source | Exact legacy behavior, foreign value grants nothing | A9/A10 |
| Owned malformed but unselected marker | No eager new value decoding | Remains opaque until selected, then atomic refusal after old checks | A5/A6/A9/A10 |
| Valid imported owned v1 marker | Same declared semantics as generated, no authenticity promise | Same strict physical envelope and conflict rules | A9/A10 |
| Constructed Some(default) | Keep internal Option-sensitive equality, use prepared raw at public comparison boundary | No marker inferred from omission, uncorrelated new guarantee refuses | A3/A5/A10 |

The format change is intentional private bookkeeping with public persisted-output compatibility consequences. It is not schema or Word acceptance merely because rPrChange remains in its normal slot. Qualified parent/content/cardinality, existing checked source grammar, actual namespace declarations, duplicate/attribute value handling, MC syntax and external application behavior are distinct proofs. This story adds no raw XML ingress or general validator. A12's Word marker-loss gate is mandatory, not waived by a successful Native reopen.

## Dependency readiness

Registered dependency remains none. F291 is an already integrated completed LOCAL provider whose Character and explicit-empty distinctions remain unchanged. F383/F384/F385 and carried F286 share code/resources but acquire no invented formal edge. Respect exclusive source-writer scheduling and repin before implementation.

F387's genuine LOCAL provider edge is proposed here, not registered by editing a shared HLD/status record. Its future contract must adopt the three-state F386 contract only after independent F386 approval, actual local gates, zero-finding microscope and integrated source ancestor of the consumer Base. A real F386 LOCAL gate requires actual Native compare and accept/reject all/selectors on literal absent/self-closing/paired-empty controls, pending-save/reopen and resolved-save/reopen, actual revision kind/count and repeat emptiness, qualified attribute/foreign/malformed controls and atomic refusal, plus F386-bound scoped verification. It includes current source-bound repaired success and retained historical exact-applicable failure evidence. It cannot be satisfied by this plan, a source review, the old probe, empty diagnostics or oracle-only future promises.

The full Word16.115 retention and final installed/schema/resource/hash49/SemVer union remain mandatory final debt even if the workflow permits a later formal LOCAL dependency-prefix checkpoint. No provider completion or F387 start is authorized now. Any future formal edge must preserve that final debt in both sole plans and shared records.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Actually reproducing pair with absent destination properties, generated property change and Accept | Exact edited text/property presence and retained raw payload, resolved count matches selected revisions, second compare has zero actual new revisions | Native, Python, CLI | `resolved_generated_run_properties_do_not_invent_empty_destination` | Installed/public union and exact reporter/donor pair if available |
| A2 | Same pair with Reject, plus reverse formatting transition | Exact original destination, then zero actual revisions on repeat comparison with that destination | Same | `rejected_generated_run_properties_restore_exact_presence` | Same final union, no inferred symmetry |
| A3 | None versus imported empty, paired empty, whitespace-only shell and inherited/direct property cases | Raw absent, self-closing None and paired-empty Some(default) remain distinct through pending and resolved save/reopen in all three granularities, with untouched source bytes retained and exact Q183 changed-property composite | Native and public lifecycle | Extend existing scalar equality control and existing integration carrier | Installed and hash49 union |
| A4 | Attributes/opaque children on BOTH rPr roots with bold-to-italic supported delta, namespace aliases/lookalikes and raw neighbors, plus absent/present contrasts | Q183 literal pending current = edited supported slots plus original unsupported root/children/bindings, prior = original. Accept/reject and both reopened states equal those literal projected destinations, original diagnostics retained, compatible both-present succeeds and specific absence conflict refuses atomically | Native, installed Python/CLI save/reopen | `run_property_resolution_preserves_imported_opaque_shells` with mixed opaque and source-presence subcases | Schema/native Word qualification, three raw/model destinations qualified separately, actual new evidence pending |
| A5 | Unsupported property source or late checked-reader/writer failure | Original error identity/order and immediate-input package/model/held state unchanged | Native plus binding error boundary | Existing atomicity carrier with actual failing seam | Full source/resource union under F286 |
| A6 | Zero/one/multiple property changes, selected and unselected authors/ids/dates, nested physical owners | Exact selected count, unselected raw revisions retained, supported owner routes agree | All-story Native/Python/CLI | Existing revision selector carrier extended with generated/retained pair | Installed selectors and related-story union |
| A7 | Reopened redline and resolved result, copied operation-local metadata unavailable | Same source-qualified absent/self-closing/paired-empty behavior after pending save/reopen, real Empty versus Start/End output and None versus Some preserved, no hidden cache | Native and installed Python/CLI | `reopened_generated_property_resolution_retains_presence_contract` | Archive/WASM/preservation and memory qualification |
| A8 | Default/explicit Run, Word, Character, formatting respected and ignored | Existing defaults and ignore projection retained, actual revisions inspected separately from diagnostics | Native/Python/CLI | Bounded mode rows on A1/A3 | Existing complete granularity/ignore suites |

Intake C17 maps to A1/A2/A7. B15 maps to A1/A2/A8 with distinct diagnostic and revision assertions. Imported-property, unknown-source and atomicity registration promises map to A3 to A7. Historical Source2 applicability is qualified separately above. No new current RED, repaired run, Word output or donor gate is recorded by these rows.

Additional rows retain A1 to A8 without narrowing the original intake:

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A9 | Owned three-state grammar, missing marker, aliased URI, foreign/unknown-version, malformed selected/unselected | Exact v1 semantics only at selected valid physical owner, all malformed owned selected state values/locations including directly consumed numbering markers refuse after old descendant/retained-child checks, no eager unselected failure | Native/Python/CLI | `generated_property_provenance_is_selected_and_namespace_qualified` | Installed public union and existing XML/source riders |
| A10 | Source-less or inconsistent derived owner, Some(default), multiple changes, retained marker/opaque attributes and wrong-kind owned marker | No guessed absence, existing first errors before new refusal, original package/model/held inputs unchanged, legacy unmarked/foreign and unselected numbering positives unchanged, retained numbering-child error wins | Native plus public error boundaries | `generated_property_provenance_refuses_conflicts_atomically` | Full F286/source/resource and installed refusal union |
| A11 | Same original text with edited supported properties and differing opaque attrs/children on both roots, paired inserted publication twice, granular cloned owners, all unchanged callers | Q183 current-slot/presence authority is edited but root/opaque authority remains original. Literal pending/A-R/reopened assertions preserve original QName dependencies and diagnostics, no edited opaque replacement, no broad both-present refusal, no extra story read/quota | Native and installed Python/CLI generators | `property_source_is_independent_of_run_content_and_prior` with both-present mixed opaque and absent/present cases | Actual scoped resource and final F286 union, actual pending/reopened three-shape evidence still due |
| A12 | Pending generated three-state DOCX opened/saved in Word16.115, then Native and installed resolution/recompare | Marker and namespace survive actual native save, both destinations and actual revision emptiness agree. Marker loss fails the gate | Word then Native/Python/CLI | Native pending roundtrip is local preparation only | Actual Word16.115 session, provenance/steps/input-output hashes and preserved final debt |

## Test matrix

| Case | Modes or states | Expected agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | No properties to explicit supported formatting, Accept and Reject, save/reopen, second compare | Each exact destination and zero new actual revisions | Removing change marker but retaining an invented empty owner |
| C2 | Explicit imported empty versus absent, default and all explicit granularities | Original distinction remains observable | Global None/empty equality or blanket rPr elision |
| C3 | Original bold/root stamp/opaque-left versus edited italic/different stamp/opaque-right, both present and aliased bindings, plus absent/present contrasts | Literal pending current italic+original opaque/root, prior original bold+opaque/root, Accept/Reject and reopened states follow original unsupported policy with old diagnostics. Both-present succeeds, exact absence-conflict refusal retains old error priority | Whole edited raw root replacement, original supported-slot retention or broad opacity refusal |
| C4 | Direct body run plus retained cell/control/related-story run chosen by source route | Same rule at the actual physical owner, neighbors untouched | Main-document-only repair or numeric ordinal substitution |
| C5 | Two authors/ids with one selected, both actions | Only selected changes resolve | Treating all property owners as generated or ignoring selection |
| C6 | Reopened pending redline without process-local metadata | Same behavior or approved source-qualified refusal | Runtime flag masquerading as saved provenance |
| C7 | Late failure and unavailable source beside a successful ordinary case | Existing atomic refusal and successful compatible case | Broad rejection or skip of mandatory read |
| C8 | Text edit plus formatting edit, ignore_formatting true/false | Actual revised text and declared formatting projection, separate diagnostic observations | Diagnostics-empty helper hiding new formatting revisions |

Use representative physical owners for distinct publishers and expand only where caller inspection shows different policy. Do not claim the full Cartesian product or omit a publisher merely because a shared helper exists. No rendering delta is promised. If the qualified repair affects accepted paint, retain the existing final render rider rather than invent a local oracle result.

| Additional case | Modes or states | Required discriminator | Wrong implementation rejected |
|---|---|---|---|
| C9 | Three exact state values, rejected both/old value aliases, unmarked legacy and valid owned import | Exact selected owned semantics without authenticity claim | Guessed absent preimage from empty prior spelling |
| C10 | Preferred prefix foreign URI, alternate prefix owned URI, unknown version, bare local name, inherited/rebound bindings | URI admission and collision-safe MC/QName retention | Prefix-name matching or global namespace rewrite |
| C11 | Malformed owned selected versus unselected, wrong kind/duplicates, directly consumed numPr ins/Reject with empty/nonempty retained output, plus admitted opaque numPr/del with zero selected revisions and exact preservation in both directions, unmarked/foreign positives and retained-child failure | Both direct numbering return paths validate marker itself after descendants/retained computation, old retained-child failure wins, unselected/plain/foreign source unchanged | Child-only validation, missed direct consumer, eager extension error or changed first error |
| C12 | Owned ambiguous lineage, legacy multiple changes, retained unselected revision and opaque current child skipped by old retained helper | Exact bounded refusal with legacy positives | ORed flags, first-prior substitution or silent opaque drop |
| C13 | Granular cloned left/right source, original text with edited properties, source-less Some(default) | Both actual physical sources, old scalar inequality and explicit unavailable-source policy | Address lookup of a cloned edited run or omission-as-absence |
| C14 | Pending Word16.115 native save then accept/reject and repeat | Actual marker retention plus raw/model destination and revision collections | Native-only roundtrip or accepted marker loss masquerading as Word compatibility |

### Q189 literal raw/model lifecycle matrix

Each admitted row must qualify literal inputs first, inspect actual pending revision kinds/counts and state attribute, SAVE/REOPEN THE PENDING REDLINE, then run separate Accept and Reject, save/reopen each resolved result and repeat compare against its literal policy-projected destination. Assert actual story_revisions emptiness separately from diagnostics and preserve unselected controls. Do not qualify these future results from a runtime flag or an edited input reparse alone. The six historical P/F/E-P/E-F/R-absent/R-empty routes remain separate evidence, with only the actual original Source2 outcomes attributed. The new paired/whitespace and state-output rows remain unexecuted.

| Original / edited physical property state with same text A unless noted | Pending state / existing route | Accept raw/model destination | Reject raw/model destination | Status and discriminator |
|---|---|---|---|---|
| Bold / absent | current-absent, RunPropertyChange | raw false, model None, no rPr | raw true, Some(bold) | Historical F failure applies to old product, repaired persisted state unexecuted |
| Bold / self-closing empty | current-self-closing, RunPropertyChange | raw true, actual Empty rPr, model None | raw true, Some(bold) | Historical E-F failure applies, distinguishes absence and paired-empty false fixes |
| Bold / paired empty | No state, RunPropertyChange | raw true, Start/End rPr, Some(default) | raw true, Some(bold) | New actual local control due, missing marker cannot mean self-closing |
| Bold / whitespace-only paired empty | No state, RunPropertyChange | raw true, paired and Some(default), changed composite separator policy | raw true, Some(bold) | New actual control due, no promise to copy all RHS lexical whitespace |
| Absent / bold | prior-absent, RunPropertyChange | raw true, Some(bold) | raw false, None | Historical R-absent raw Reject failure applies, repaired result unexecuted |
| Self-closing empty / bold | No state, raw original prior preserved | raw true, Some(bold) | raw true, actual Empty prior, None | Actual historical R-empty Reject/reopen/repeat already passes, retain not relabel as repair |
| Paired empty / bold | No state, raw original prior preserved | raw true, Some(bold) | raw true, paired prior, Some(default) | New actual paired-prior control due |
| Absent / paired empty | prior-absent, genuine None-to-Some(default) modeled delta | raw true, paired and Some(default) | raw false, None | Proves prior-absent does not imply a nonempty current model |
| Paired empty / self-closing empty | current-self-closing, genuine Some(default)-to-None delta | raw true, actual Empty, None | raw true, paired prior, Some(default) | New actual control due, tests the shape-only modeled delta |
| Self-closing empty / paired empty | No state, genuine None-to-Some(default) delta | raw true, paired and Some(default) | raw true, actual Empty prior, None | New actual control due, no extra prior state needed |
| Bold A / absent B, and Bold A / self-closing B | Existing del/ins pair, no property-state attribute | absent case false/None, self-closing case true/None | original true/Some(bold) | Historical P/E-P failing Accept applies. Both immediate inserted publications must emit the actual target shape |
| Absent / self-closing empty, without supported modeled delta | No new state or invented rPrChange | Existing supported/no-op/refusal policy, not a fabricated shape revision | Existing source policy | Explicit branch-exclusion control, both models None cannot justify combined flags |

Cross the deciding current-self-closing cases with original root attributes and aliased QName/binding dependencies but no surviving child. The resolved Empty element retains those original attributes and bindings, and reopening still projects None. Add a corresponding original opaque child/comment/PI and retained unselected revision case: the owned shape action refuses atomically after old errors instead of dropping payload. Keep the Q183 nonempty italic plus differing opaque-child compatible positive beside it, so the specific shape refusal cannot become a broad both-present refusal.

A3/A7/A9 own these exact shape/persistence assertions. A4/A11 own the composed root/opaque provenance, A5/A10 the contradiction/old-error boundaries, and A12 the mandatory actual Word16.115 pending-save retention of ALL three state values. Changed current properties use the declared source-aware composite. Untouched ordinary buffers and unselected opaque records keep byte preservation. No F291 global equality, lower IgnoreEmptyProperties behavior or prior payload content is changed.

## Rejected alternatives

- Blanket None/empty equality or empty rPr removal violates imported/F291 identity.
- Resolver-only guessing cannot recover the prior absent preimage.
- Runtime-only state does not persist through reopen.
- Marking prior rPr adds lower root-attribute preservation and post-reject leakage risk.
- Property-only del/ins changes revision kinds/counts/selectors.
- Author/date/id bits, private package parts and broad comparison exemptions are not this mechanism.
- A Content enum cannot select edited properties when the content source intentionally stays original. The explicit property_source argument supplies edited presence/supported-slot correlation, while Q183 composition retains original unsupported/root authority.
- PreserveAttributes or Ignorable alone cannot establish Word roundtrip retention.
- Donor success counts or diagnostic emptiness do not prove actual current revision membership.

## Test plan

The test gate is **regression**. Add modules/cases to existing carriers only. Candidate Native carriers are comparison.rs/revision.rs existing test sections and `crates/rdocx/tests/regression_test.rs`, with public Python in existing `test_python_docx_parity.py` and CLI in existing `tests/integration.rs`. No new binary or module file is authorized.

Local evidence must include actual admitted exact-source-applicable historical failure or a new old-source failure, and actual fixed-source success for A1/A2, retained A3 controls, A4 raw-source checks and a discriminating A5 failure. Batch cases sharing each executable. Keep a source-specific kill for blanket empty removal, globally equating None/empty, losing saved provenance and resolving unselected changes. First inspect the actual repair before selecting compiled mutants. Run pinned Rust1.97.1 with locked/offline/jobs2 and stack8388608, independent microscope to zero defects/smells/nitpicks and `/verify --scoped F-X386`. Do not run full suites per worker.

Final integrated evidence includes installed Python3.9/3.12 and CLI lifecycle/count/typing coverage, existing schema and Word16.115 qualification where the repair changes produced markup, WASM/build/archive riders, immutable49 hash checks and seven samples, all original performance/memory contracts, three-host SemVer/F321 and `/verify --full`/sprint review. These are pending. A self-generated input cannot discharge a native-produced promise. Retain unavailable unreduced inputs and actual Word actions as explicit debt.

Bind retained Source2 evidence through Root's complete applicability proof. A changed plan, status or documentary timestamp alone does not require repeating the old aggregate. A product/compiler-input change, changed premise or unreached new case requires its own actual evidence. Historical observations do not claim a new current execution. Fixed source must actually pass the repaired branches, including pending save/reopen before resolution, paired/whitespace empty, all new grammar/refusal controls and both inserted publications.

Keep an actual sensitivity/compiled mutant kill for each plausible wrong rule: blanket empty removal, None/empty equality, missing persisted state, current-self-closing changed to absent or paired output, unmarked paired-empty collapsed to Empty, marker-loss accepted as pass, wrong property source at either inserted publication, missing right granular source, eager unselected validation, foreign URI admission, both accepted, ambiguous lineage, opaque payload drop and bypassed old first error. The actual implementation determines the smallest discriminating mutant edits, rather than inventing passing mutant credit in advance. Schema and Word are separate final evidence, no self-generated native claim. Public atomic refusal must inspect held/fresh state through the existing authority boundary.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`
- `docs/hld/14-development-backlog.md`

## Risk routing

| Matched trigger | Required reading / additional evidence |
|---|---|
| Parser or serializer and XML placement | HLD04 and HLD06 placement/preservation rules, qualified required prior cardinality and child order, byte-preserved opaque roundtrip, alias/foreign/duplicate/value controls, affected schema gate and actual Word16.115 native retention |
| Published behavior and serialized compatibility | HLD10 and structural rules, unchanged signatures plus explicit owned output extension and atomic refusal disposition, final F321 three-host SemVer union, publication dry-run/archive size rider once at final gate |
| Shared semantic consumers | Differential composition rules, all explicit publisher/source roles above, same-input Native/Python/CLI compare/list/resolve/save/reopen, installed typing and held-state atomicity |
| Grammar, empty and versioned imported states | Selected/unselected owned versus legacy/foreign, absent/self-closing/paired/whitespace and None/Some controls, exact first-error and opaque-conflict refusals |
| Contributed issue acceptance | Original C17/B15 and unreduced inputs, independent diagnostic/revision assertions, retained provenance and actual old/fixed outcomes |
| Resource-sensitive source/serializer work | Preserve checked reader/Field/emission effects, observe additional right-source clone only for real delta, no all-story parse or relaxed budget, final F286 NativeAll/PythonAll/RSS/timing |

No new binding API, flag, trait, module, file, numeric conversion, font baseline or performance allowance is proposed. Existing binding/WASM consumers still earn applicable final installed/check/archive gates. No status change occurs in this design-only revision. Future completion edits must run their affected policy checks. HLD files listed above are implemented before verification, using current intent rather than history. No HLD is changed under this plan-only lease.

## Hash harness

Expected unchanged for the immutable49 entries. No re-recording is permitted. Any affected sample delta is a blocking finding requiring a separately reviewed declared behavior explanation, never automatic baseline replacement. The generated-property pair needs its own literal source regression because the harness samples cannot establish it.

## Implementation checklist

- [x] Read actual Source2 six-case/12-branch evidence and Root whole-product applicability, retaining historical attribution.
- [x] INT selects the definitive explicit property_source/owned v1 three-state mechanism and compatibility/refusal policy.
- [x] Specify adopted pass1 Q183 current-supported/original-opaque composition and Q184 direct numbering validation, preserving original criteria.
- [x] Specify adopted Q189 state grammar, current-self-closing action and actual raw prior-shape proof, with new actual controls still due.
- [x] Obtain actual independent full contract pass2 before plan approval. Separate start or claim remains pending.
- [x] Repin implementation Base and retain exact historical applicability only where valid.
- [x] Implement changed producer/resolver callables and both inserted publications, preserving all original criteria and unchanged caller roles.
- [x] Obtain actual repaired GREEN and required new source-bound RED/controls, raw/model assertions, installed/public atomicity and discriminating mutants.
- [x] Update every listed HLD file, obtain independent microscope to zero defects/smells/nitpicks and scoped verification.
- [ ] Prepare/integrate and retain all final Word/installed/schema/resource/hash49/seven-sample/SemVer/full-sprint debt.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S961-INT-183 | F-X386 A4/A11 and preserved original unsupported policy | Compose edited supported slots and actual edited presence with original unsupported root/opaque/QName authority, retain both-present success and diagnostics | INT adopted actual pass1 D1, b98af603. Contract closed by actual full pass2 e17196c0 and approved by INT under the standing ruling. Runtime gates remain pending |
| Q-S961-INT-184 | F-X386 A9/A10 direct selected numbering consumer | Call the owned helper on each selected numbering marker after old descendants/retained errors and before both successful returns | INT adopted actual pass1 D2, b98af603. Contract closed by actual full pass2 e17196c0 and approved by INT under the standing ruling. Runtime gates remain pending |
| Q-S961-INT-189 | F-X386 A3/A7/A9 and full lifecycle | Rename the unshipped draft marker to state in the same v1 URI, with prior-absent/current-absent/current-self-closing only. Preserve raw original prior shape and implement source-qualified current Empty action | INT adopted Q189 after source-supported information-loss disclosure. Contract closed by actual full pass2 e17196c0 and approved by INT under the standing ruling. Runtime gates remain pending |
| Q-S961-INT-138 | F-X386 A1 to A12, preserved F291 and future F387 | Repair source-qualified run properties with explicit independent property source and owned v1 state attribute. Selected-only validation and conflict atomic refusal. Accept serialized extension compatibility, no public surface or authenticity guarantee | INT adopted readiness3 under the standing user ruling in the current design revision. Registration scope ce323bc7 retained. Plan approved after actual full pass2 e17196c0. Source implementation and provider completion remain pending |

No product-choice question is deferred to the absent user. Q189 is registered and adopted by INT, and the state mechanism above supplies its design remediation without claiming execution. Factual/runtime proof remains due. Actual independent full contract pass2 e17196c0d4cefc4fd850137f7713d1795fc18f88ed7e39b8aecd98afe0b55ca7 reports0defects0smells0nitpicks on the complete assessed draft. INT approves this plan under the standing user ruling. Actual Word retention is a gate, not an unanswered choice or waived risk. A failed native retention result requires a newly reviewed decision and cannot be converted into a pass by metadata or a fallback hack.

## Contract closure disposition

Actual independent pass1 SHA `35e1799450bcb8ece7d081d704fa2e67d526f9da8174a0d7ca2a5144acf72e28` reported 2 defects, 0 smells and 0 nitpicks. INT registered/adopted D1 as Q183 and D2 as Q184. This distinct normal remediation concretely supplies the original-opaque/edited-supported compositor and directly consumed numbering-marker validation. The later actual full pass2 closes both findings. Q189 now closes the disclosed empty-form design with one coherent state attribute and three source-backed mutually exclusive states, retaining A3/A7 and actual evidence debt.

This revision supplies one concrete grammar/signature family, explicit current/prior/text ownership, all direct publisher and comparison callers, selected-only entry/first-error ordering, constructed/imported states, A1 to A12 and local/final evidence. It does not self-award independent closure. Borrow viability, actual implementation, malformed XML handling in the selected helper, exact resource charges, new branch outcomes and native retention remain unexecuted implementation/final evidence. Actual independent full contract pass2 assessed all A1-A12 and source/consumer contracts, independently rehashed358 current compiler inputs and corroborated the complete Native inverse. This is design approval only. No worker is implementing F386 now. Its future worker acknowledges this revision and any provider changes before product edits.

## Historical INT raw and modeled premise correction, Q159 and Q161

The following paragraphs retain the attributed earlier Source1/premise-correction state. Current Source2 and the selected mechanism are recorded separately, rather than treating these historical pending claims as current status.

Actual historical preapproval session70109 compiled and listed the one aggregate, then returned test101/outer2 at E-P input qualification. Root authenticated40196checks3294389715bytes0, all5168source files358compiler inputs,595archives538current,651runtime members and74rawrows. P/F actual initial comparison and expected routes complete with bounded Accept/Reject observations, but complete six-case collection remains false. Preserve the raw log and partial classifier, no full semantic RED or current-canonical feature result.

The original fixture premise and classifier conflate qualified raw rPr presence with modeled run.properties presence. Existing self-closing empty_a/empty_b literals map through lower RunChildAction::IgnoreEmptyProperties and modelNone while rawpresence stays true. Paired empty start/end tags use a different path and remain separately unqualified. Keep all original literal bytes, qualify raw and modeled presence independently with hardcoded case expectations, and do not alter the lower parser or normalize property equality.

The corrected proposal3 has actual independent input-premise pass2 SHA39da25f9,0defects/0smells/0nitpicks, after proposal2's missed Native/classifier destination caller was recorded in pass1. All three helper consumers now receive explicit modeled expectations, including the same Accept/Reject branch selecting literal body/rawpresence. Entire post-input suffix byte equality is false, while all actual comparison/resolution/count/route/atomicity/raw-modeldestination/save/reopen/repeat ASSERTIONS and all five fixture literals remain exact. This approves only applying the reviewed test/capture correction as a separately frozen Source phase, not implementing F386 or closing persisted provenance.

Use only the same already owned physical historical probe tree and exclusive target after exact Source1before/full-inverse/allother5167source and357compiler-input preservation, actual old artifact/595archive538current retention and resource admission. Capture new source metadata honestly and treat oldSource1catalog as historical. No target is shared between trees. The later actual Source2 characterization is separately qualified below. Design approval, current-source implementation claim and all original consumers/backend/schema/Word/hash49/F286/fullfinal obligations remain pending.


## Actual Source2 characterization and retained evidence

The historical Source2 aggregate actually ran as session43107, exit101. Production check, lib-test build and exact positive list returned0. All6 initial comparisons were admitted through their expected routes, and all12 Accept/Reject branches yielded211 raw observations. P/F/E-P/E-F Accept destinations disagree with the literal raw/model expectations, while R-absent Reject retains a raw-presence mismatch. These mismatches already exist immediately after resolution and persist after reopening. R-empty presence/model destinations agree. This is bounded historical-source characterization, not a current canonical RED or proof of a product repair. Self-closing empty is qualified separately from raw absence. Paired and whitespace-empty variants remain unexecuted.

Independent actual runtime evidence pass1 is clean, report9a350056f72797b6eff47d580aafdb57106c333b874b2a21cf3cf28812770961. Root authenticated48603checks4969189663bytes0, all654runtime members and1190retained archives with538current-output correspondences. The runtime seal is7da32988c40085ee7deb988b75cde8ff1f09e03cbd3ee8bb51b39febd437665c. After actual independent review and a fresh exact538-output-to-archive verification, Root retired the finished5.7GiB diagnostic target. All Source and actual runtime/archive evidence remain retained. Deleted original paths are documentary only and supply no future live artifact or compiler authority.

## Attributed provenance discovery and current revision

Readiness1's earlier candidate and readiness2's incomplete checkpoint remain retained unchanged. INT subsequently adopted readiness3's definitive explicit property_source mechanism in this sole draft. The frozen readiness3 private manifest is `8d5b28f70a4e795fee9af6ac7104753c1d3c2cd713986942bade230a0efc4882` and mechanism is `21e7598c8f3e3d33e251d2b8bd7efb5a91074b2231209ce91a1520cb2896ef32`. Earlier competing sketches are historical discovery only and are not active mechanisms.

Root retrieved the official [ECMA-376 Part3 fifth-edition archive](https://ecma-international.org/wp-content/uploads/ECMA-376-3_5th_edition_december_2015.zip), ZIP `42294159fbbbe9393ccadac95b859d7729cc68d908898bcbe31034dda059daa8` and PDF `3742ae2573fcf2eec6878ee345bf540541b77df47f09a57603851ca2d02dfa13`. Exact source/text copies remain in F386-mce-primary1. Local legacy QName plumbing is not a current normative PreserveAttributes or Word guarantee.

Historical probe target retirement and actual Source2 evidence remain as attributed above. Newly authenticated whole-product applicability does not resurrect deleted target paths, grant executable reuse or claim current execution. These source applicability observations grant no implementation or provider completion. The separate INT design approval below changes only delivery metadata.


## INT approval

Approved under the standing adopt-INT-recommendation ruling after actual independent full contract pass2 e17196c0d4cefc4fd850137f7713d1795fc18f88ed7e39b8aecd98afe0b55ca7. The assessed draft was c9f0bc200b0286bba54ad4deee2bb3257e4010bfbcc2d15c9ac4a8a32414af18. Q183/Q184/Q189 are closed in the contract, with all A1-A12 and mandatory unobserved Word16.115 retention/full final evidence retained. This approval does not claim Source implementation, a new execution, LOCAL provider completion or worker readiness through the global draft gate. The story is approved and unclaimed.

## INT carrier-only amendment for independent delivery

Under existing Q-S961-INT-138, INT adopts the independent carrier-only scheduling assessment in F-X386-delivery-readiness-pass-1.md, updated SHA25630acafdfb78bdf6bc269ad51a9f816182c562e5b8361f358d89765fd6fb87e91. Use the existing Python comparison/resolution carrier test_python_docx_parity.py instead of test_core.py, after F383 integration releases it. That carrier already supports the same installed public calls, raw ZIP member views, held/fresh state, selectors, both resolutions and pending/resolved save/reopen. Preserve every A1-A12 input, assertion, supported version, raw absence/Empty/paired distinction, atomicity and final Word retention obligation. Do not import private test_core helpers, create a file/framework or relabel these cases as oracle parity. This routing-only amendment removes the concrete F382 carrier conflict without changing the approved production mechanism. F382 keeps test_core.py. Comparison/revision and CLI source ownership begins only after F383 integration, with explicit separate HLD sections and sequential compiler scheduling. Current Base and historical Source2 applicability must still be reconciled before implementation.

## Current post-F383 Base reconciliation

Before claim, INT reauthenticated revision.rs7e1d4c0f86426f0f354bdbaf3664fa16905c4153d33a0f6d46d517208b9e731b and completed F291 plan f1c1d146d9dbdf36c53d0a89acee44676edbfcb8fb30107db52f35213754e0c4 unchanged. Current comparison.rs is54703ca488b5914bbdfd847e72bee5bb6f3d643e28ccd1d715cd18fdf491b54c after reviewed F383 integration b257856a. INT compared the complete production prefix with the old23533230 preparation image: its only delta removes the one-Text counter and permits depth-one Text or GeneralRef in source_text_fragment. The property publication and resolver callables targeted by F386 remain unchanged. Preserve the integrated reference-leaf behavior and tests. New F375 table/test changes and F348 field changes also mean the historical whole-input Source2 equality must not be asserted against this new Base. Retain Source2 as attributed characterization, require a genuine current-Base old-source semantic RED in the fresh approved carrier, and qualify new repaired branches normally. No retired probe, executable, controller or target is reused. Native comparison/revision, existing Python parity and CLI carrier ownership is released by F383 integration. F382 retains its distinct namespace/comment production files and test_core.py. HLD comparison property sections and comment namespace sections remain separate, with one sequential compiler lane.

## Q-S961-INT-809, separate F386 design approval from execution status

Register under S96.1 F-X386. Before claim, both shared F386 execution rows contained approved, while the canonical claim contract requires pending and reserves approval for the sole design plan and run state. INT adopts the exact two-row correction to pending, retaining the approved plan, approved run-state design and no owner. This normalizes execution metadata without revoking design approval or claiming implementation. Existing derived pending counts already include those approved rows and do not change. Require affected metadata checks before the ordinary clean-tree claim. NextQ810.

## Q-S961-INT-812, qualify the actual F386 body element

Register under S96.1 F-X386. The first current-Base batch compiled but all twelve cases failed an observer premise before comparison: direct_word_element_spans_in_scope expects a supplied element root, while the test supplied only main_body_source's inner body range. INT adopts the test-only correction to derive the actual enclosing body bounds, close that physical element through existing source_child/context handling and inspect its actual paragraph children/spans. Preserve literal inputs, expected two paragraphs and raw/model assertions. No product change or synthetic source owner follows. Initial failures retain zero semantic RED credit. Corrected baseline2 actually admits twelve cases through comparison, pending save/reopen and resolution, with seven presence/shape semantic failures and five controls. Historical Source2 remains separately attributed. NextQ813.

## Q-S961-INT-813, use the current F386 attribute decoding API

Register under S96.1 F-X386. The first scoped all-targets check passed but emitted five unique deprecation findings, duplicated across lib/test builds, in new code at comparison.rs:13359 and revision.rs:2582,2644,2898,3147. INT adopts the repository's existing decoded_and_normalized_value(XmlVersion::Implicit1_0, start.decoder()) form at those exact sites. Preserve qualified-name/state admission and original error ordering, with no lint suppression or unrelated payload rewrite. Original CHECK1 snapshots and ten emitted warning records remain retained. Corrected compilation, semantic GREEN and final scoped lint are still required. NextQ814.

## Q-S961-INT-815 to Q-S961-INT-818, close F386 first implementation findings

Register all four under S96.1 F-X386. Q815 is the overbroad PriorAbsent Reject guard at worker revision.rs:3155, which treats ordinary supported current bold/italic bytes as retained opaque content and fails actual cases5/14. INT adopts existing protected_source_residual on the actual selected rPr with genuine inherited bindings, omitting only the exact selected direct change and ordinary top-level ASCII separator gaps. Preserve all other events, child payload, attributes, opaque/namespace obligations and old prior/descendant/render/retained errors. Require no protected residual in addition to the pure-prior, retained-output and root checks. Existing residual model-shared tables retain unknown attributes on modeled children that CT_RPr's typed projection can lose. No new parser/API/allowlist or whole-run/story read is selected. One bounded selected-fragment traversal and its actual work remain due to qualification.

Q816 is the literal pending '<w:i/>' observer at comparison.rs:25680, which rejects legitimate namespace-bearing Empty syntax. Require the actual direct qualified italic child and actual true modeled value, retaining prior bold/no italic and all opaque/root/literal destination assertions. Q817 is the case15 error predicate: require actual Error::Other and the specific self-closing run properties retain content message, with no any-error surrogate. Q818 is the two unused own-test imports reported at comparison.rs:25814 and :25886, removed without suppressions or assertion changes.

Independent classification assessment in F-X386-prior-absent-classification-contract-pass-1.md supports the selected existing source-residual route and its limits. Require positive other-supported-slot/alias/separator controls and negative unknown child attributes, nested extras, opaque events and retained revisions, preserving first errors and atomicity. Earlier19-case15PASS/4FAIL observations remain historical. Corrected source, actual GREEN, public consumers, mutants, scoped and independent implementation review remain required. NextQ819.

## Q-S961-INT-821, constrain F386 pending checks to the actual edited owner

Register under S96.1 F-X386. The mixed opaque property test iterates every physical run's rPr in the whole document, including the deliberately untouched paired-empty sentinel, while requiring the edited owner's x:stamp. INT adopts a test-only constraint to all actual run-property owners within the first direct qualified body paragraph, selected by real XmlTree ancestry/bounds. Preserve del/ins descendants, require a nonzero owner count and retain all root/opaque/current/prior/true-italic/literal destination assertions plus the exact untouched sentinel. Add source span and ancestry diagnostics. A missing attribute on a genuine edited owner must still fail. The earlier19-of20 result remains historical and the sentinel explanation is not assumed until affected execution passes. No product behavior changes. NextQ822.

## Q-S961-INT-822, retain the F386 paired-publication diagnostic

Register under S96.1 F-X386. The Q821 affected mixed-case run reached a later nonempty-diagnostic assertion at comparison.rs:25639. Current paired_run_replacement at :24049 accepts the diagnostics vector but does not report the old unmodeled-property predicate, unlike compared_run_xml_impl at :20849. The approved Q183 contract retains this diagnostic across actual publishers.

INT adopts exactly one existing formatting_diagnostic at the successful non-delegated paired-return boundary, after both source publications and revision wrappers succeed, using the passed location and unmodeled_run_properties_differ predicate. Preserve ignore-formatting and existing ignored-field policy, early field delegation, projected/no-op behavior, original message and inter-run call order. Do not report per inserted publication or relax the assertion. Add mode/text-pair failure context. Required affected mixed/ignored execution and independent final source review remain due. NextQ823.

## Q-S961-INT-825, distinguish unmatched F386 insertion provenance

Register under S96.1 F-X386. The diagnostic-only mixed run actually places urn:right and edited y root/opaque state inside Character inserted owners for alpha beta to alpha gamma, rather than only in content context. Independent unmatched-insertion-shell contract pass1 confirms the approved publisher table at plan:171/:173, None policy at :119 and separate paired Some policy at :177. Existing genuinely unmatched Insert with policy_shell None owns its edited source shell. This does not permit edited opaque state on paired or correlated cloned owners.

INT adopts owner-specific literal test expectations after retaining actual unmatched publisher/source correlation for those observed owners. Remove the overstrong package-wide URI ban, not the mandatory original-provenance assertions. No blanket ins exemption or fabricated original correlation. Every actual equal, paired and correlated cloned owner retains original x root/opaque/bindings, edited supported italic and original prior bold, with both paired-publication and granular-clone positive witnesses. Preserve diagnostics, untouched sentinel, source state, pending and both resolved/reopened literal destinations. Genuinely unmatched inserted state follows the existing own edited shell policy and must have its own explicit expectations. Actual source-backed observation and affected runtime remain required, with independent final review. No product namespace or correlation policy changes follow this test finding. NextQ826.

Q825 actual finite row qualification is Character alpha beta to alpha gamma. Retained output has seven correlated owners with current italic/X and prior bold/X, deleted original bet bold/X, and exactly two right-only inserted owners: qualified ins id7 with text g and id9 with text mma, each italic/Y without rPrChange. Current Insert validates left None and right Some and selects the actual right source in its None/policy_shell fallback. INT authorizes exact owner-specific expectations for this one row, not an allocator or correlation change. Accepted ordered text fragments are a,l,p,h,a,space,g,a,mma, with Y only on g/mma. Rejected fragments are a,l,p,h,a,space,bet,a, all bold/X and no Y. Require exact two unmatched witnesses and preserve every other mode/text row's X provenance, both paired-publication and clone positives, qualified ancestry, prior/root state, diagnostics, sentinel, source and reopened observations. These are retained actual output premises, not a reusable origin certificate or an inferred new GREEN.

## Q-S961-INT-826, repair review prose punctuation

Register under S96.1 F-X386. The tracked-only prose gate finds one prose semicolon in F-X386-unmatched-insertion-shell-contract-pass-1.md:7 after the new report is tracked. INT adopts the single sentence-boundary substitution and retains the exact original bytes and before/after identities in canonical scratch F-X386-review-prose-q826-20261124. No finding, contract, product or runtime evidence changes. The earlier pre-tracking prose result did not include that new report. Rerun the tracked prose gate. NextQ827.

## Q-S961-INT-827, correct the F386 literal test payload access

Register under S96.1 F-X386. Q825 combined CHECK stopped with a type error at comparison.rs:25943 before test build or body execution: RunContent::Text holds CT_Text, so the actual string is value.text.as_str(), not value.as_str(). INT adopts only that existing-field access correction in the new literal fragment observer. Preserve all literal expectations and ownership predicates, original CHECK101/source/diagnostics and no semantic execution credit. No production change. Batch corrected cases with other ready required controls at the next compiler lease. NextQ828.

## Q-S961-INT-828, preserve actual direct numbering selection grammar

Register under S96.1 F-X386. Independent F-X386-q184-numbering-selection-contract-pass-1.md establishes one contract defect, zero smells and zero nitpicks. The unshipped Q184/C11 claim that direct numPr/del is selected is inconsistent with current and Base grammar. revision.rs:3918 admits only ins under numPr, :3765 constructs metadata only for modeled elements, and selected_owner_markers at :3507/:3529 requires that metadata.

INT adopts the precise active-plan correction and an actually admitted coherent opaque numPr/del control with distinguishing payload. Both resolution directions must select zero and preserve immediate bytes/model/held state, without eager owned-state validation. Preserve existing modeled ins/Reject empty/nonempty return checks and old first-error priority, plus actual valid deletion consumers in supported paragraph, hyperlink, control, run-property and row-property contexts. No product grammar, qualification or selection expansion. The full pre-amendment plan is retained in canonical scratch F-X386-q828-plan-before-20261124.md. Earlier Q184 historical design descriptions remain attributed and are superseded only for this incorrect direct deletion callability claim. Actual added control, remaining strict grammar cases and independent final implementation review are required. NextQ829.

## Q-S961-INT-831, independently reopen the numbering test input

Register under S96.1 F-X386. The new23-body CHECK stops101 before build or bodies at comparison.rs:26753, where the opaque numbering test calls nonexistent Document.clone(). INT inspected the fixture: it is already reopened from the modified package and remains unedited before its per-direction loop. Adopt independently reopening that same actual document.package.clone() with existing Document::from_package for each direction. Preserve admission expectations, exact input bytes, zero-selected assertions and package/model preservation. No product, grammar, source substitution or semantic RED credit. Retain original failed CHECK and tiny forward/inverse evidence. Keep the current full microscope freeze unchanged until that review ends, then enter a distinct remediation phase and obtain affected execution/review. NextQ832.

## Q-S961-INT-832 to Q-S961-INT-834, close F386 full microscope coverage gaps

Register three findings under S96.1 F-X386. Independent full microscope pass1 ends with four defects, zero smells and zero nitpicks. D1 is existing Q831, not a new ID. The ended review releases the full source freeze for a separate normal remediation phase.

Q832/D2 cites test_python_docx_parity.py:1918/:2004 and CLI integration.rs:10569/:10736. Current successful public matrices use simple presence/formatting forms, while opaque public cases only refuse. INT adopts compatible both-present bold/X to italic/Y positives in BOTH existing public carriers, with qualified pending current/prior original root/opaque/bindings and edited supported slots, existing diagnostic, input/held/sentinel checks, pending and both resolved save/reopen and repeat actual zero revisions against literal projected destinations. Preserve the authorized unmatched Insert distinction where applicable. Native success or public refusal cannot discharge these A4/A11 positives.

Q833/D3 cites comparison.rs:26396/:26422. The purported nonempty numbering control fails the old prior error before new validation. INT adopts a genuinely admitted nonempty retained sibling that renders successfully before selected owned numPr/ins provenance refuses, plus plain/foreign or unknown-version positives for successful empty and nonempty returns with exact remainder/counts. Preserve the old-error control, exact new error and complete unchanged state, opaque numPr/del zero-selection and unchanged grammar. This must discriminate skipping validation only on the nonempty path.

Q834/D4 cites comparison.rs:22450. INT adopts an actual generated-state preferred rdocxPr/mc collision control with genuinely USED inherited and child-local opaque QName/MC obligations. Require fresh correctly expanded state and MC names without changing prior bindings, exact opaque preservation, pending save/reopen and both resolved destinations, beside an ordinary positive. Imported lookalike negatives cannot discharge the producer branch. No new parser or product algorithm change is authorized solely by this test finding.

Batch Q831 and these coverage repairs in existing carriers, preserve full before/after and prior qualified outcomes, then require affected compilation/execution, independent successor review, meaningful mutants and scoped gates. Any actual product contradiction needs precise same-owner adjudication. Word retention of all three values and every final gate remain open. NextQ835.

## Q-S961-INT-835, preserve exclusive attribute branches in the collision test

Register under S96.1 F-X386. Freeze2 CHECK stops101 before test build/bodies at comparison.rs:26954: the decoded String value is moved into the owned-state result at :26951 and then potentially reused by an independent MC condition. INT inspected both predicates. Their fixed expanded namespace URIs are distinct, so the second branch is mutually exclusive with the first. Adopt only else-if control flow for that second test-only branch, with both predicates, decoded values and assertions unchanged. No clone, product change or semantic RED credit. Retain original failed CHECK and exact forward/inverse repair evidence. Full affected pass2 has ended with zero source findings on Q831-Q834, allowing this distinct remediation phase. Corrected Native25, CLI mixed execution and tiny independent affected review remain due. The separately executed new mixed Python three-mode cases passed on both interpreters under exact unchanged-wheel applicability. NextQ836.

## Q-S961-INT-836, observe current model bytes in the prefix collision test

Register under S96.1 F-X386. Corrected CHECK/build pass and Native25 reaches24 passing bodies. Only Q834 fails at comparison.rs:26926 because its initial in-memory observation reads the old cached package after compare, before finding rPrChange. Compare updates the model and to_bytes serializes a candidate rather than replacing self.package. The failure is a stale test observation, not proof of missing generated state.

INT inspected both Q834 raw XML reads and existing Document::main_part_with_body_spans at document.rs:31674, which calls serialized_main_part for actual current-model bytes. Adopt that existing provider for the inspect_opaque closure and generated-state loop only. Retain every generated state/MC/QName/opaque assertion, actual pending/from_bytes/reopened model observation and both literal resolved destinations. No global helper, product publication or package-update behavior changes. Preserve the failed body and all24 passing bodies. Run only the corrected affected case after CHECK, with a tiny independent affected review. The new mixed CLI three-mode body and installed Python three-mode rows on both interpreters already passed separately. NextQ837.

## Q-S961-INT-837, expose the collision test's actual namespace context

Register under S96.1 F-X386. Q836 CHECK/build pass and the corrected Q834 reaches a later root_scope predicate at comparison.rs:26892 expecting mc to retain urn:occupied-mc. Earlier opaque/current-text observations pass, but the failing message does not show actual current XML or bindings. No fixture, namespace-policy or product conclusion follows that predicate alone.

INT adopts diagnostic-only actual XML and root_scope context on that unchanged assertion. Preserve predicates, source, prior failed receipts and all qualified results. After the active F376 compiler boundary, execute only this affected observation, then assess actual used opaque scopes and MC obligations before any assertion or product change. Do not narrow to local-name checks, assume declaration relocation or treat this as a demonstrated producer defect without bytes. The concrete message-only forward/inverse is frozen separately. NextQ838.

## Q-S961-INT-839, qualify the generated-state collision publisher

Register under S96.1 F-X386, retaining Q834/D4 as open until actual qualification. Independent generated-collision-fixture contract pass1 confirms the Q837 bytes contain whole-run del/ins and no rPrChange. Opaque direct run siblings change modeled-boundary signatures and select paired replacement. Foreign mc is preserved locally, so guessed document-root declaration placement is not the required semantic predicate. This supplies no marker collision credit and establishes no product defect.

INT adopts the source-backed test-only replacement: retain equal text A, absent-to-bold properties, sentinel and two real documents. Put genuinely used inherited preferred-prefix collisions and QName/MC obligations on the first paragraph opening. Put genuinely used distinct child-local bindings and attributes on its supported w:t opening. Use identical openings/text on both sides and no opaque direct run siblings. Existing text/paragraph source preservation and ordinary comparison provide this carrier without new admission or product changes.

Require actual RunPropertyChange and qualified direct rPrChange with prior-absent BEFORE collision assertions, excluding whole-run del/ins as producer qualification. Check effective bindings and expanded names at each paragraph/text attribute, lexical QName/MC token and generated state/MC attribute, preserving the original foreign/child URIs and exact opaque values. Do not require a particular document-root declaration position. Preserve pending save/reopen, both literal destinations and their reopen/model/sentinel/repeat observations, ordinary positive controls and all failed fixture/diagnostic receipts. Execute the corrected case and obtain affected independent review before closing Q834. NextQ840.

## Q-S961-INT-841, distinguish physical source from normalized writer observations

Register under S96.1 F-X386. Independent text-attribute-preservation assessment pass1 explains that Q839 proves a current-writer observation failure, not yet physical preparation/publication loss. CT_Text models text and preserve_space only. Normalized main writer bytes can omit opaque text attributes while flush preserves an unchanged physical source. The earlier text-attribute control is inside retained raw VML textbox content and did not establish ordinary body-run support. The earlier stale-package diagnosis was not proven by the then-missing marker, whose fixture actually selected whole-run replacement.

INT adopts one bounded diagnostic pass on the unchanged genuine marker fixture. Capture initial package and clean current-writer bytes separately for both inputs, actual comparison_input prepared package bytes, post-compare installed package and current-writer bytes separately, and actual pending to_bytes/reopened package bytes. Retain exact openings, use-site meanings, hashes and lifecycle labels. Do not demand that an unmodeled raw attribute exist in CT_Text or infer that normalized output is authoritative physical source. Keep all final source-preservation assertions and no fixture substitution or product patch.

Only if prepared source retains an opening but installed output loses it may deeper actual typed-slot/tracked_xml observation be added. Otherwise select the correct physical output owner and keep model-state checks separate, or repair the actual earliest source owner if loss is proven. No new API, hook, parser, model field, resource experiment or admission change. The recorded current-writer failure and every earlier receipt remain immutable. Q834 remains open until genuine marker, source meanings and both destinations actually qualify. NextQ842.

## Q-S961-INT-842, format diagnostic digest bytes with the existing spelling

Register under S96.1 F-X386. Q841 diagnostic compilation stops101 before body execution because two SHA digest Array values do not implement the requested LowerHex formatting at comparison.rs:26911/:26942. No byte-owner observations ran. INT adopts the existing repository byte-iteration lowercase-hex spelling at both diagnostic-only sites, with identical digest inputs and meaning. No helper, dependency, predicate, fixture or product change, and no compiler long-type file read. Preserve the failed compilation and execute the same one affected diagnostic after the exact correction. NextQ843.

## Q-S961-INT-843, verify preservation at the proved physical output owner

Register under S96.1 F-X386. The actual Q842 diagnostic executes all ten owner observations. Both initial and prepared physical inputs retain the exact text opening. Post-compare installed and pending saved/reopened main bytes match SHA25682f93039d2a427c65eb8570e578105be416a5edb1a610fa461f6145c8e8c24c5 and retain it. Normalized current-writer output omits it already for both clean inputs. No physical preparation, publication or save loss is demonstrated.

INT adopts correcting only the two Q834 readers to the actual physical package main at the proven compare/resolution/reopened lifecycle points. Preserve the complete Q839 supported fixture, actual marker qualification, expanded scope/QName/MC/opaque values, current-model properties, both literal destinations and repeated observations. Remove temporary diagnostic machinery from the permanent case while retaining all exact diagnostic source/log/owner bytes in scratch. Do not require the normalized writer limitation as product behavior and do not change production. Affected microscope6 is zero defects, zero smells and zero nitpicks. Corrected CHECK/build/one-case execution passes, completing the current Native25 qualification as the unchanged prior24 plus corrected1. Mutants, scoped and final gates remain due. NextQ844.

## Q-S961-INT-846 and Q-S961-INT-847, qualify mutation sensitivity and preserve the one-byte splice

Register under S96.1 F-X386. Q846 retains the original15 campaign exactly:13 compiled semantic kills and two initial survivors with zero kill credit. Independent first-publication assessment proves only successful-output equivalence for exact M07 under the current branches, not universal Result/error equivalence. Keep that limit and the literal source-role contract, with no invented compound-error witness or successful-case sweep. M08 is requalified using four existing literal lifecycle cases: two actual semantic failures and two passes after successful compilation, exact restoration. A separate M16 first-publication ignored-source-guard variant is killed by the existing ignored-formatting case with an actual retained-children refusal. There are now15 distinct meaningfully killed variants, plus uncredited M07, not a claim that all initial15 were killed. No existing first-error criterion or final rider is waived.

Q847 is one strict Clippy byte_char_slices site at revision.rs:2684, emitted twice. INT adopts only [b'/'] to *b"/", both the identical one-byte array passed to the same splice. Affected microscope7 is zero findings and preserves prior semantic applicability without new binary credit. Corrected strict Clippy and three narrow self-closing/root controls actually pass on final restored source. Original lint, campaign, survivor and all follow-up packets remain distinct. Normal preparation still requires reconciliation of the complete local evidence and every named pending final gate. NextQ849.

## Local implementation checkpoint for sprint-final-acceptance

The claimed implementation Base is8905ebad93b1210475d7d5a2625542f1970d9577, preserving the integrated F383 reference-gate correction and F291 equality contract. Current source and all four HLD impact files implement the approved Q183/Q184/Q189 contract and adopted Q843/Q846/Q847 rulings. Plan status remains approved and execution remains in-progress. Preparation is authorized without final delivery completion.

Fresh current-Base baseline2 reached seven semantic failures and five controls after input, compare, pending save/reopen and resolution qualification. Current Native25 is the retained24 plus corrected collision1. Installed Python27 per interpreter and real CLI lifecycle21, atomic2 and mixed3 modes are independently qualified. Final strict Clippy covers both changed Rust crates across all targets/features, and the three affected self-closing/root controls pass. Formatting, prose and adapter checks pass on applicable inputs. Independent LOCAL evidence pass1 and affected microscope6/7 each report zero defects, smells and nitpicks.

Fifteen distinct compiled variants have meaningful semantic kills through the immutable first campaign and separate M08/M16 follow-ups. Original M07 remains an uncredited survivor with only successful-output branch equivalence established. No universal Result-equivalence claim, compound-error witness or first-error waiver is inferred. Exact source restores and Q847's identical one-byte spelling proof preserve the recorded applicability.

Evidence is retained in the worker's existing F-X386 scratch progress and the directly named qualified-native-public-evidence-20261124, mutants1, m08-followup, m16-ignored-publication and final-scoped-evidence-20261124 packets. Historical setup, compiler, observer and semantic failures retain their original attribution. The permanent collision case observes proved physical installed/saved bytes separately from normalized writer output.

Final integration and acceptance remain unticked. Mandatory debt includes actual Word16.115 pending-save retention of all three state values, schema placement, original unreduced donor/issue inputs, immutable49 hash entries and seven samples without re-recording, whole workspace/installed/typing/WASM/documentation union, final-source F286 and performance, hosted CI, three-host strict SemVer, F321 version and full sprint verification/review/close. No final gate is claimed by local preparation.


## Actual current LOCAL provider prefix, 2026-11-28

Root adopted this approved genuine LOCAL checkpoint after F402 source integration2c167fab, its256-test/two-skip post-status policy pass and verified permanent custody. F402's oracle-only correction has an independent clean working microscope and actual complete20-positive/two-negative body0. Four other current focused F386 controls already pass on directly applicable shipping source. The original failed clone oracle, historical Native25/Python27/CLI campaigns,15 real sensitivity kills, uncredited M07 and original provenance limitations remain their actual separate epochs.

Current applicability analysis8b276cda and companion526d2743 bind38 named functions,37 exact to the original integrated provider. Paired replacement transports the same two property-source operands through its reviewed caller change. All four assessed provider/consumer files remain exact after later F341's unrelated template-only cleanup. This closes the named current LOCAL readiness frontier without claiming old campaigns were rerun. Existing F386 execution/run metadata becomes done/completed and its owner clears to unblock only the formal provider edge.

The plan remains approved. Actual final Word retention, schema placement, original unreduced inputs, installed binding/full/typing/WASM/docs union, immutable49 deterministic hashes, final-source performance, hosted CI, SemVer, version preparation and sprint review/close remain pending. No final delivery ledgers are written and F387's failed characterization is not repaired or approved by this prefix. New source affecting these provider/consumer rules invalidates only its corresponding evidence.
