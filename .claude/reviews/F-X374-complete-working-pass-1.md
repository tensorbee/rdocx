# F-X374, complete working microscope, pass 1

**Reviewed**: full working feature scope against Base `dd8df2fe`,17files,11802 insertions/1855 removals, plus Root's five owned HLD intent hunks at `235159cf`.
**Verdict**: 3 defects, 0 smells, 0 nitpicks.
**Recommendation**: fix the three source findings, preserve the qualified Native3 epoch, then independently re-review the actual successor. Feature LOCAL remains incomplete.

I authored none of F374. This is an independent whole-feature review under canonical plan `75358ca45113a8d2378cc3bb8a13acf0b42a4b87b5c7bc713a880fb01f13c49f`. I read current progress, applicable handovers, prior applied/resource assessments and the remaining LOCAL roadmap. Those assessments supply context rather than replacing current code inspection. Product citations refer to the frozen `rdocx-s961-f-x374-codex` worker. Only this Root report is written. No compiler, runtime, formatter, helper import, target access or remediation ran.

## Defects

### D1, Native selected comment wrappers can lose opaque root attributes

`crates/rdocx/src/comments.rs:4794`

The new Native unsupported-root predicate checks only comments/commentsExtended extra_xml at4799 and4805. It never inspects either model's root_attributes. A valid selected full111 thread whose comments wrapper has an additional opaque attribute, for example `xmlns:x="urn:F374:producer" x:owner="keep"`, therefore passes this predicate when it has no unknown root child. The same omission applies to the commentsEx wrapper.

These attributes are admitted and retained by the actual readers. Normal comments captures the whole root attribute set at `crates/rdocx-oxml/src/comments.rs:94`. The extended reader does the same at `crates/rdocx-oxml/src/comments_extended.rs:57`. The ownership reader selects qualified entries and does not reject that opaque wrapper attribute. The selected-entry publisher at `crates/rdocx/src/comments.rs:1362` carries entry data, while its context helper at `:2614` copies namespace declarations and separately resolved qualified Ignorable grants. It does not transport an arbitrary root attribute. Destination wrappers remain destination-owned, so the source attribute silently disappears instead of being preserved or refused.

The approved Native admission contract explicitly keeps unsupported selected root opaque ownership separate from supported namespace/compatibility context. The shared Q1503 correction intentionally covers declarations and resolved Ignorable only. It does not authorize dropping unknown wrapper payload. Extend the Native refusal to the actual unsupported opaque root attributes, with normal and extended fixed partners through all three Native methods and atomic state assertions. Preserve the separately disclosed unresolved/other-MC legacy boundary and the positive namespace/qualified-Ignorable cases. General admission must keep its separate policy.

This is a source-established loss path, not a newly executed reproduction. Existing C5 selected-modern and late-resource cards do not exercise this wrapper-attribute discriminator.

### D2, a failed grant snapshot omits capacities already allocated

`crates/rdocx-oxml/src/document.rs:4221`

RawMcCapture::resolved allocates its URI snapshot Vec at4221 and clones successful earlier grants at4231. A later actual capture-budget refusal returns None immediately at4228-4229. Both Vec backing capacity and cloned String capacities are recorded only after the complete loop, at4242-4252. Even refusal on the first grant loses the already allocated Vec capacity. Refusal after an earlier grant additionally loses that String's capacity. Logical copy-byte observations do not supply these distinct actual storage measurements.

The bounded receipt and sticky error still exist, so this finding concerns incomplete failed-prefix measurement rather than a demonstrated swallowed error. Querying a real current scope with several grants after prior work has left insufficient remaining capture budget reaches this prefix naturally. The contract requires actual capacities and failed-attempt observations on every outcome, independently of whether the returned optional fact survives.

Record this real Vec allocation and each real String allocation at their execution sites, or provide a complete old-error-preserving all-outcome epilogue. Add actual bounded partial-snapshot and healthy partners using the existing owner, with no reduced quota, synthetic Source or allocator-calibrated capacity expectation. Keep observation overflow separate from product error priority. The successful lower30 epoch does not cover this missing later-grant failure prefix.

### D3, both placeholder root-control callers discard the independent current RAW handoff

`crates/rdocx-oxml/src/placeholder.rs:3566`

The constructors-only/full-admission replacement route has a real admitted current-input RAW fact at `crates/rdocx-oxml/src/placeholder.rs:3468` and binds its parent cursor with controls_for(raw) at3481. Its sdt branch nevertheless passes `(captured_block_map, None)` to the substantive control reader. The separate textbox-edit root-control branch likewise passes a map plus literal None at `:3183`.

CT_Sdt::from_raw_with_mapped_context_and_maps first executes the old take/property paths, then takes or empties the parent cursor at `crates/rdocx-oxml/src/content_control.rs:2535`. Empty deliberately removes physical input authority at `crates/rdocx-oxml/src/document.rs:4790`. When a map exists, bind_capture installs the supplied None as raw_mc at `:5159`. When both new operands are None, the emptied cursor remains unbound. In neither case does the previously admitted RAW fact reach the control's nested readers. has_raw_context at `:4744` requires both the actual input and the fact, so retaining a latent Arc in empty does not repair the handoff.

These are real full current-input reader routes, rather than the separately disclosed legacy domain of genuinely produced-map-only rewrites. The approved control-handoff appendix expressly includes both placeholder callers and requires the actual same-capture RAW member independently of the map. Thus a healthy admitted RAW-only or mapped control can lose its qualified context before the nested paragraph/run producer even though the owning receipt remains live. This defeats the required RAW transport on those routes. This review does not claim a new executed public output failure.

Forward the fact derived from each exact current input/capture after the existing checks, without rebinding an unrelated parent fact by length. Keep typed control admission, property errors, old Option behavior and the outer receipt/commit boundary unchanged. Directed partners must cover both callers, with Field metadata absent and present where actually callable, and verify the qualified descendant context rather than only a nonzero work counter.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Full source scope and contract assessment

Actual branch is `work/f-x374-codex`. The reviewed scope includes Native caller routing and append, selected ordinary ownership proof, shared normal/extended entry context, all changed RAW reader/capture/writer adapters, ordinary/scoped resource ownership, record recognition, clone observation, Native/Python tests and workflow selection configuration. No held tree or unrelated source was accessed.

The private General/NativeInsert/NativeAppend enum names actual consumers. Public constructors retain General. Native insertion retains effective body defaults, source-before-destination preparation and its existing infallible boundaries. Append preserves its reserve/invalidate/style prefix, empty numbering branch and destination-wins style graph before shared import. Break publication remains in the outer candidate. Dependency discovery and final maps use the existing importer/provider mechanisms. General's strict full111 check and rich external-edge policy remain distinct. Native finite count admission is followed by the actual selected physical ownership proof, not treated as that proof itself.

The new ownership checker consumes the actual selected StoryId/XML union, checks original physical owner projection, exact physical marker sequence, duplicate projection, complete descendant definition membership, parent closure and atoms outside the transported union. It rejects selected modern entries using the actual owner relationships. Source and existing destination owners remain independently staged. D1 identifies the missing opaque wrapper-attribute boundary within that mechanism.

The RAW mechanism keeps current URI facts independent of Field maps, constructor caches, original Source and publication permissions. The current reader establishes scope, same-reader capture and actual translation. Run/control/revision/table/drawing adapters retain their own old parse and namespace behavior. Reserved records use existing private positions and exact vocabulary without adding fields to public CT_P or CT_R. Generated header pieces stay generated in numeric maps. Old no-context routes stay explicit. Actual emitted aliases, decoded URI meaning and retained lexical Ignorable value are separate concerns. D3 identifies two concrete required control ingress omissions rather than treating all None paths as faults.

Resource policy uses actual existing standalone owners or scoped remaining-work loans. The ordinary unbounded path does not acquire a new hard quota. Real outer Results settle pending new work after the old reached Result, and scoped spending is debited on both outcomes. Callback, row, optional-textbox and replacement publication stays behind its owner verdict. Reused old namespace storage remains a distinct observation rather than another allowance debit. Geometry stays outside the XML-byte quota. D2 identifies the remaining query-snapshot failed-prefix omission beyond the previously repaired admission-capacity sites.

The changes to CI and pytest configuration explicitly exclude externally supplied same-input tests from the ordinary binding sweep, while the focused required gate selects them with mandatory inputs. Missing inputs are errors rather than skips. The installed F374 test binds source, Native artifact, archive, interpreter-prefix extension and exact eight cases. Its six successes and two General point/pair refusals preserve caller distinctions, source state, held/fresh behavior and fixed saved/reopened graphs. It has not executed on this source.

Root commit `235159cf1ed7172f27375231a80f9ed4d4d0241e` implements the five approved HLD impact files as owned intent hunks. I inspected those hunks alongside current code. They retain separate caller policies and pending qualification, without transplanting newer whole HLD files into the old worker. D1 and D3 prevent the implementation from fully meeting that preservation intent. The HLD changes do not supply LOCAL acceptance.

## Independent Native3 evidence authentication

`.claude/scratch/F-X374-resource-native3-20261130/MANIFEST.json` is SHA-256 `4b027c786c41b398b2aac152fc7cad6971b1938c0d4ace9e0f230de3fe7de493`. All142 payload hashes independently match. HANDOVER is `624abadcaa1438352648c59f31fa3f9b8dccf6d8f2600d30a1ba4bf5b1772997`. Current7333 tracked inputs,355 source entries,30 configuration entries and24 Native source entries independently match the actual checkpoint maps. Worker progress matches its exact saved afterimage. The source epoch remains `02adb78873e88e7bdbd1673d790d40b6b24b58939d6f220f5f9181ccfd5efdbf`.

All nine actual child END records have exit0, complete child termination and qualified before/after guards. Actual Cargo JSON contains successful build-finished, no compiler messages and the two selected genuine library-test artifacts. Their copied bytes authenticate through the manifest: lower60258408bytes, SHA-256 `0918572f931a8f134c7816566d4edf4a4c4d8128810de98f58dc682a5df2fc27`, upper235322792bytes, SHA-256 `251986c940ebd634ab6f3c4f73b08b3d1b7f4fd40ac0206795f64d5a678a6818`. The actual bounded build uses the pinned toolchain, locked/offline/jobs2 and both library manifests. Parent/effective compiler environment and per-phase guards remain scoped private evidence, not printed personal data.

The lower exact catalogue and actual body have30 distinct expected names,30 passed,0 failed/ignored and the standard libtest footer. Upper positive and negative catalogues each contain their sole exact aggregate. Their actual stderr contains exactly21 required positive PASS cards and9 required refusal PASS cards, with independent cohort footers. Each body also has its actual one-passed libtest footer. All24 distinct C3 mode/shape/textbox public-call markers are present. These are30 Native card memberships across two real aggregate bodies, not30 process tests or Word observations.

The actual eight-record Native same-input manifest binds source JSON `031de7a887a7deac2ee35696db1926e85efb54c77ac4adf02aabdd397f06f0eb` and the copied upper artifact. Labels are C1-I, C2-I, C3-I-point, C3-I-pair, C4-I, C8-I, C9-I-header and C9-I-footer. Every host/donor/native payload independently matches its stated size/hash. All24 are genuine readable ZIPs with CRC success, unique member names, content types and package relationships. Extra C5 sidecars are retained outside that eight-record claim. This is an authenticated Native-produced archive, not an installed Python result.

Native3 therefore qualifies its named lower30/public21/refusal9 evidence on this exact epoch. It neither covers the three new review discriminators nor proves full feature LOCAL. Prior OLD, product and resource failures retain their own qualified frontiers, including quarantined premise/oracle failures. They are not relabeled as current source results or recreated merely for this review.

## Remaining work

The remaining-local-prep handover is unperformed roadmap debt. Current affected39 sweeps, fresh integration/regression artifacts, reviewed meaningful compiled/restored mutations, actual fresh installed eight-case Python run, current strict/scoped checks and a clean successor full microscope remain due. Mutants need separate note/comment-map discrimination and the required RAW route/context/resource boundaries, rather than arbitrary errors or compile failures. Every approved HLD item, normal prepare/integration and original final full verify, Word/schema, Source/resource/performance, immutable49baseline, F286, hosted CI, SemVer/F321, sprint review/close and separate release approval remain required.

Only this review was changed. Review ended before remediation.
