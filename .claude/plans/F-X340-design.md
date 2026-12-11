# F-X340, Write mail merge and bibliography source parts without redundant namespace declarations

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X334
**Test gate**: regression

Draft revision 2 of 2026-11-14, written under `/design --draft` for the claude INT. It answers design contract pass 1 (`DESIGN/F-X340-design-contract-pass-1.md`, sha256 f3961acf, 2 defects, 2 smells, 4 nitpicks) and the INT's rulings on it. Revision 1 is kept as `DESIGN/F-X340-design.rev1.md` (sha256 b868dcf8). Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f340-design-1` (`DESIGN`). The prototype is evidence only and is not a product change.

| Finding | Where answered | How |
|---|---|---|
| D1 | Problem 3, Approach 3, A11, A12, C12, N11, Dependency readiness | `SourceXml::parse` records physical offsets: it adds `story_xml_source_displacement` to both reader positions and compares the declaration guard with it. That is the reviewer's verified fix, `bibliography.rs` 75a43100. Add, replace, remove and `set_bibliography_options` now work on a collection that starts with a byte order mark (BS1 to BS4, BS6, BS7), which also folds in the pass's outside finding 2. Mutant N11 drops the displacement and fails exactly those six legs |
| D2 | A13, A14, A15, C11, N10, Risk routing, Contract closure | The every-part scan gains F-X334 revision 3's `foreign` check for `w`, `r` and `b`, and A15 reads "nothing unresolved and nothing foreign". Legs FB1 to FB3, FR1, FW3, DB1 and DB2 are added. Mutant N10, the prefix-only rule (`field.rs` 4448c742, the reviewer's), is C11. It fails FB1, FB2, FB3, FR1 and FW3, and also the residual FW2 and FV2, where it writes F-X340's own generated children into the foreign `w` |
| S1 | Problem 1, HLD impact | The root rule is `ensure_fixed_word_prefix` (`rdocx-oxml/src/settings.rs:3590-3611`). The premise now reads: the root binds `w` to WordprocessingML, a nested group may rebind it, and the rule reads the actual scope. FW3 shows the prototype declaring `w` 32 times under a foreign-`w` odso, correctly. The HLD 04 sentence no longer claims anything about `w` under the root |
| S2 | Pins, Dependency readiness | Re-pinned to canonical 353320b4, with F-X320 integrated, plus the F-X334 revision 3 prototype. Both revision 1 probe logs reproduce byte for byte on the 17 revision 1 legs. The helper hunk lands 7 lines later and the mail merge hunks 5 earlier, as the reviewer measured |
| N1 | Pins | The revision 1 diff added 263 lines, not 258. Revision 2's adds 268 and removes 43 |
| N2 | Pins | Every line is cited in the re-pinned Base or prototype only, so no bracket remains |
| N3 | Spec reference | The mail-merge source metadata paragraph is HLD 04 lines 737 to 744 |
| N4 | Problem 1, Semver, Consumer map, A10 | `Document::mail_merge`, `mail_merge_sections` and the rich variants are consumers whose output bytes change. MM1 is the control leg |
| Outside 1 | Findings outside scope, A16 | Settings writes under a group that rebinds `w` are F-X347, after F-X340. FW2 and FV2 are pinned at today's behaviour as residual legs, which F-X347 moves |
| Q-F340-1 | Open questions | Now also covers D1's fix |

Historical design pins: canonical `sprint/s96.1` at 353320b4, which integrates F-X320 (2523a3af) and F-X329: `field.rs` 1a57d36f, `bibliography.rs` 50fcb0f4, `document.rs` 070bdd12 (sha256 prefixes). The design Base is canonical plus the F-X334 revision 3 prototype, `s961-f334-design-1/proto/f334r3-proto.diff` (80e9ccb2), applied with `patch -p1` without conflict: `field.rs` 31e77a05, `bibliography.rs` b6ff6755 and `document.rs` dd964f21, the reviewer's composition. Every `field.rs` and `bibliography.rs` line cited below is a line of this Base unless it names the prototype. The prototype changes only `field.rs` (693eef7d) and `bibliography.rs` (75a43100). Its diff is `DESIGN/proto/f340r2-proto.diff` (eb882f75, 268 added and 43 removed lines). It is revision 1's `f340-proto.diff` (a4736e31, 263 added and 40 removed, applied without conflict) plus D1's five lines. Copies are `DESIGN/proto/field.f340r2.rs` and `bibliography.f340r2.rs`. All runs used `git archive 353320b4` exports under `/private/tmp/s961-f340r2-*`, each with its own `CARGO_TARGET_DIR`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` and the pinned oracle bin first on `PATH`, removed with `rm -r` afterwards (`DESIGN/logs/r2-cleanup.txt`). Revision 1's logs stay as they were. Revision 2's carry an `r2-` prefix.

## Problem

Two writers build every element they publish with its own namespace declaration, and one reader gives the second of them offsets 3 bytes short in a collection that starts with a byte order mark:

1. **Mail merge settings and recipient data.** `set_mail_merge_package` (`field.rs:4664`) splices generated `w:mailMerge` and `w:odso` children into `settings.xml` through `splice_mail_merge` (`:23387`) and writes `recipientData.xml` through `encode_recipients` (`:22229`). Four helpers write the declarations:
   - `push_valued_element` (`:23739`): `<w:{local} xmlns:w=... w:val=.../>`. It serves the mail merge text settings, the `fieldMapData` children and the recipient children.
   - `push_relationship_element` (`:23751`): `<w:{local} xmlns:w=... xmlns:r=... r:id=.../>`. It serves `w:dataSource`, `w:src` and `w:recipientData`.
   - `field_map_elements` (`:23765`): thirty `<w:fieldMapData xmlns:w=...>` slots.
   - `synthetic_odso` (`:23553`): `<w:odso xmlns:w=...>`.

   The settings root binds `w` to WordprocessingML: `ensure_fixed_word_prefix` (`rdocx-oxml/src/settings.rs:3590-3611`) adds `xmlns:w` to a root that lacks it, also on a root whose own prefix is `ns0`, and refuses a root that binds `w` elsewhere (FW1). It checks only the root. A nested `w:mailMerge` or `w:odso` may rebind `w`, so the rule reads the actual scope at each placement rather than assuming the root's. Under a scope that binds `w` to WordprocessingML, every `xmlns:w` above is redundant. `xmlns:r` is needed where no ancestor binds `r`, but it is repeated on each relationship element. `Document::mail_merge`, `mail_merge_sections` and the rich variants copy the authored settings and recipient parts into each output, so their outputs carry the same declarations (MM1).
2. **Bibliography source authoring.** `add_bibliography_source` (`bibliography.rs:1926`) and `replace_bibliography_source` (`:1958`) build `<b:Source xmlns:b=...>` and every child with its own `xmlns:b` (`source_element` `:1479`, `contributor_value_xml` `:1486`, `contributor_xml` `:1510`, `authored_source_xml` `:1518`, the appended `b:Author` `:1793`), then splice them into the collection part `customXml/item1.xml`. Under a root that binds `b`, every declaration is redundant. Under a Word-style root that binds the namespace only as `ns0`, or a default-namespace root, the `b:Source` declaration is needed and every one below it is redundant.
3. **Byte order mark collections.** `SourceXml::parse` (`bibliography.rs:475`) records node offsets from `NsReader::buffer_position`, which does not count a leading byte order mark. In a collection part that starts with one, every `node.full` and `node.content` offset is 3 bytes short. The Base splices 3 bytes early, so `add_bibliography_source`, `replace_bibliography_source`, `remove_bibliography_source` and `set_bibliography_options` all refuse such a collection atomically, though `bibliography_sources` reads it (BS0 to BS7). Revision 1's placement helper passed the same offsets to F-X334 revision 3's physical-offset `namespace_scopes_at` and refused with a field error instead.

Observed on the Base by `DESIGN/probes/fx340_probe.rs`, run as an example of the Base export (`DESIGN/logs/r2-base-probe.log`). Every leg saves, reopens and scans every XML part of the package for redundant declarations (a declaration below the root whose prefix and namespace equal the binding the element already inherits), for unresolved prefixes and for foreign names (a `w`, `r` or `b` name that resolves to a namespace other than its OOXML one), F-X320's and F-X334 revision 3's methods. Revision 1's 17 legs give the same lines as `logs/base-probe.log` apart from the added `foreign` field.

| Leg | Route | Base |
|---|---|---|
| M1 | `set_mail_merge_package`, External source, one mapping, one recipient (pass 1's reproducer) | `settings.xml` 5061 dc734242, 37 redundant. `recipientData.xml` 420 398f1327, 3 redundant |
| M2 | Embedded source, two mappings with `language` and `dynamic_address`, two recipients, all four text settings | `settings.xml` 5758 ef18f0ff, 44. `recipientData.xml` 741 5274ae36, 6 |
| M3 | M1, reopened, then a second call with another mapping and recipient | `settings.xml` 5495 cc8ae690, 41. `recipientData.xml` 3 |
| M4 | M1 with the text settings on a settings root that binds Word only as `ns0` | `settings.xml` 5428 7542b4e1, 41 |
| M5 | an existing `w:mailMerge` with an `w:odso` that the rebuild keeps and splices into, `w` and `ns0` roots | 5332 e6a6e31f and 5429 a4cc3f32, 40 each |
| M7 | M5 whose existing `w:odso` binds `r` itself | 5384 be73872e, 42, the generated `w:src` and `w:recipientData` repeating `r` too |
| S1 | two authored sources in a new collection | `customXml/item1.xml` 2656 82be6881, 24 redundant |
| S2 | one source added to a Word-style collection whose root binds the namespace only as `ns0` | 1848 36823806, 11 (the `b:Source` declaration is needed) |
| S3, S4 | `replace_bibliography_source` adding an editor, a publisher and a city, `b` and `ns0` collections | 2110 2573abc1, 19, and 1713 665f6dd3, 7 |
| S5 | two sources added, then one removed | 1378 edc88511, 12, all from the authored source that remains |
| BS1, BS2 | `add_bibliography_source` to a collection that starts with a byte order mark, `b` and `ns0` roots | refuse, `ill-formed document: expected </b:Source>, but </b:Sour<b:Source ...> was found` and the `ns0` equivalent |
| BS3, BS4 | `replace_bibliography_source` there, `ns0` and `b` roots | refuse, `qualified name ns0:TitEnginescer</ns0:Title` and the `b:` equivalent |
| BS6, BS7 | `remove_bibliography_source` and `set_bibliography_options` (Chicago) there | refuse, `attribute value not closed` and `style attribute source range disappeared` |
| BS0, BS5 | controls: the same collection read, and BS4 without the mark | BS0 `ok 1`. BS5 1057 ba367f47, 6 redundant |
| FB1 to FB3 | an `ns0` collection whose root (FB1 add, FB2 replace) or source node (FB3 replace) binds `b` to `urn:foreign-b` | 1872 9c0891fc, 11, and 1119 fe21748c and 1119 271aa7e9, 3 each, nothing foreign |
| DB1, DB2 | a default-namespace collection, add and replace | 1740 79b99668, 11, and 1019 505866fb, 3 |
| FR1 | M1 with all text settings on a settings root that binds `r` to `urn:foreign-r` | `settings.xml` 5756 6c7617c0, 45. `recipientData.xml` 420 47fcab10, 3 |
| FW3 | FR1 into an existing `ns0:odso` that binds `w` and `r` to foreign namespaces | `settings.xml` 5832 990a69bd, 12 |
| BM1 to BM4 | M1 with all text settings on settings parts that start with a byte order mark: `w` and `ns0` roots, an existing odso, an odso that binds `r` | 5385 05a9e400, 5466 f0c61530, 5344 9dab0872 and 5422 c7c0b5eb, 41, 41, 40 and 42 |
| MM1 | `Document::mail_merge` output 0 of an authored Embedded package | `settings.xml` 5270 550f56c1, 39. `recipientData.xml` 420 47fcab10, 3 |
| FW1 | a settings root that binds `w` to `urn:foreign-w` | refuses on both trees, `settings binds the reserved w prefix to a foreign namespace` |
| FW2, FV2 | residual: an `ns0` settings root whose `ns0:mailMerge` binds `w` to `urn:foreign-w`, without and with the text settings | 5405 8ddb0462 and 5993 fa806a0f, 39 each, and 4 and 12 foreign names written by the settings model (F-X347) |
| M6, O1 to O4 | controls: `remove_mail_merge_package`, `set_bibliography_options`, document variables and settings toggles on `w` and `ns0` settings roots, `add_custom_xml_store` | clean |

No part of any package holds an unresolved name on the Base. The only foreign names on either tree are FW2's and FV2's, written by the settings model.

**Behaviour search.** The literal search covers every line that holds `xmlns:` in product code of `crates/rdocx/src`, each file cut at its `mod tests` line (`DESIGN/logs/r2-inventory.txt`, 298 lines, 49 of them in `field.rs` and `bibliography.rs`). The only writers that publish generated elements into `settings.xml`, `recipientData.xml` or a bibliography collection are the ones above. The collection root (`create_collection`, `bibliography.rs:1905`), the recipients root (`field.rs:22231`) and the custom XML item properties root (`bibliography.rs:1891`) declare on a part root, where the declaration is needed. The settings model writer (`CT_Settings::to_xml`), document variables and toggles, `set_bibliography_options` and `add_custom_xml_store` write no redundant declaration (O1 to O4). The every-part scan agrees. Across the 499 saved parts of the Base's 40 legs, every redundant declaration is in one of the three target parts, from one of the writers above. Revision 1's `DESIGN/logs/inventory.txt` was cited but never saved, and `r2-inventory.txt` replaces it.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, the bibliography source paragraph (lines 43 to 49), "Unmodeled members, namespace scopes, repeated producer values ... remain preserved."
- `docs/hld/04-opc-and-packaging.md`, the mail-merge package paragraph (lines 73 to 81) and the mail-merge source metadata paragraph (lines 737 to 744).
- `docs/hld/10-bindings-spec.md`, the bibliography paragraph (lines 1498 to 1503) and the mail-merge authoring paragraph (lines 2882 to 2900).
- `s961-f334-design-1/F-X334-design.md` revision 3, Approach 1, the scope helpers this story reuses and the byte order mark displacement.
- `docs/hld/14-development-backlog.md`, F-X340, line 9650.

## Approach

Two files change, `crates/rdocx/src/field.rs` and `crates/rdocx/src/bibliography.rs`. One rule, F-X334's applied to these writers: **a generated element declares only the bindings its subtree uses that the scope inside its parent lacks, once, on the top-level element of each placed fragment. A retained element keeps its own declarations.** A binding counts as held only when the scope binds the same prefix to the same namespace, so a prefix bound elsewhere is declared again (FB1 to FB3, FR1, FW3).

### 1. Two helpers in `field.rs`, beside F-X334's

```rust
/// The scope inside the element whose start tag spans `start..start_tag_end`
/// of `xml`: the scope in effect at `start` plus the element's own
/// declarations. It holds for an empty element too, which may gain children.
pub(crate) fn element_inner_scope(
    xml: &[u8],
    start: usize,
    start_tag_end: usize,
) -> Result<BTreeMap<String, String>>

/// Declare on each top-level element of `fragment` each binding of
/// `available` whose prefix a name in that element's subtree uses and that
/// `scope`, the scope where the fragment is placed, does not hold.
pub(crate) fn close_used_namespaces(
    fragment: &[u8],
    available: &BTreeMap<String, String>,
    scope: &BTreeMap<String, String>,
) -> Result<Vec<u8>>
```

`element_inner_scope` (prototype `field.rs:9760`) reads F-X334's `namespace_scopes_at` at `start` and adds the declarations of the start tag, read with a `quick_xml::Reader`, an empty value removing the binding. Both offsets are physical byte offsets, as F-X334 revision 3's `namespace_scopes_at` expects. `close_used_namespaces` (prototype `:9813`) walks the fragment with a `quick_xml::Reader`, records for each top-level element the prefixes of every element and attribute name in its subtree (`xmlns` attributes excluded), and inserts with `xml_fragment_with_namespaces` each one whose binding the scope does not hold with the same namespace: `scope.get(prefix) != Some(namespace)`. F-X334's `close_field_result_namespaces` (`:9759`) declares a fixed binding on every top-level element. These writers place elements that use `r` beside elements that do not, so the used-prefix test keeps `xmlns:r` off `w:query` and the text settings.

### 2. Mail merge

- `push_valued_element`, `push_relationship_element`, `field_map_elements` and `synthetic_odso` write bare elements.
- Two private items name the bindings and place a fragment:

```rust
/// The bindings generated mail-merge settings elements use.
fn merge_bindings() -> BTreeMap<String, String>        // w and r

/// Declare on each top-level generated element of `bytes` the mail-merge
/// bindings it uses and `scope`, where it is placed, lacks.
fn placed_merge_element(bytes: &[u8], scope: &BTreeMap<String, String>) -> Result<Vec<u8>>
```

- `splice_mail_children` (`:23415`) computes `element_inner_scope` of the `w:mailMerge` region and places with it every generated child it queues or replaces: the four text settings through `queue_text` and `text_action`, which gain a `scope` parameter, `w:dataSource` here and in `mail_child_action` (`:23479`), which gains the same parameter, and the synthetic `w:odso`.
- `splice_odso_children` (`:23565`) gains a `scope` parameter and places `w:src`, `w:recipientData` and the thirty `w:fieldMapData` slots with it. `rebuild_odso` (`:23519`) passes the existing `w:odso`'s own inner scope, so an odso that binds `r` keeps `r` off its generated children (M7), and an odso that binds `w` or `r` elsewhere gets WordprocessingML `w` and relationships `r` declared on each generated child (FW3). `synthetic_odso` passes `merge_bindings()` as the scope, so its children are bare, and its caller then declares on `w:odso` what the `w:mailMerge` scope lacks. That is `r` on a writer-made settings part: one `xmlns:r` on `w:odso` replaces one on each of `w:src` and `w:recipientData`.
- `encode_recipients` keeps `xmlns:w` on the `w:recipients` part root, and its children are bare.
- The removal path (`splice_cleared_mail_merge` `:22721`, `clear_odso` `:22792`) generates nothing and is unchanged.
- The settings part is re-serialised without a byte order mark before any splice, so the settings offsets are physical on both trees (BM1 to BM4 save, redundant only on the Base).

### 3. Bibliography sources

- `source_element`, `contributor_value_xml`, `contributor_xml`, `authored_source_xml` and the appended `b:Author` write bare `b:` elements.
- One private helper places a fragment inside a source node:

```rust
/// Declare `b` on each top-level element of `fragment` when the scope inside
/// `node`, where the fragment is placed, lacks it.
fn place_source_xml(xml: &[u8], node: &SourceXmlNode, fragment: &[u8]) -> Result<Vec<u8>>
```

- `add_bibliography_source` places the authored `b:Source` inside the collection root.
- `replace_source_xml` (`:1648`) places the appended properties, LCID and `b:Author` inside the source node, and a replaced contributor value inside its role node.
- `create_collection`'s root keeps `xmlns:b`.
- A retained producer element keeps its own declarations (Q-F340-3).
- `SourceXml::parse` (`:475`) adds `crate::document::story_xml_source_displacement(xml)` to `start` and `end` and accepts the XML declaration at `start == displacement` instead of 0:

```rust
// Physical offsets: the reader skips a leading byte order mark.
let displacement = crate::document::story_xml_source_displacement(xml);
loop {
    let start = displacement + reader.buffer_position() as usize;
    // ...
    let end = displacement + reader.buffer_position() as usize;
```

  `place_source_xml` passes `node.full.start` and the node's start tag end to `element_inner_scope`, so these offsets reach F-X334's physical-offset reader. Every other consumer of `SourceXmlNode` offsets (the splices in `add_bibliography_source`, `replace_source_xml`, `remove_bibliography_source` and the style attribute edit of `set_bibliography_options`) indexes the same bytes, so physical offsets repair them too. The callers of `element_inner_scope` in the mail merge path pass offsets from the re-serialised settings part, which has no mark.

### What changes and what does not

| Input | Before | After |
|---|---|---|
| A generated mail merge or source element under a scope that binds its prefix to its namespace | declares it | declares nothing |
| A generated element under a scope that lacks a prefix it uses, or binds it to another namespace | declares it on every element | declares it once, on the top-level element of the fragment |
| `xmlns:r` on generated relationship elements | before `r:id` on each, `<w:src xmlns:w=... xmlns:r=... r:id=...>` | after the last attribute of the top-level element, `<w:dataSource r:id="rId1" xmlns:r=...>`, or once on a synthetic `w:odso` |
| A collection part that starts with a byte order mark | every source mutation refuses | saves, the mark retained |
| Part roots (`w:recipients`, `b:Sources`) | declare their namespace | unchanged |
| Retained producer elements, an existing `w:odso`, Word-written sources | their own declarations | unchanged |

### Semver and outputs

`rdocx` (published 0.17.0) gains no public item and changes no public signature. Saved bytes change for `set_mail_merge_package` (Native and Python `Document.set_mail_merge_package`), for the outputs of `Document::mail_merge`, `mail_merge_sections`, `mail_merge_rich` and `mail_merge_sections_rich`, which carry the authored settings and recipient parts, and for `add_bibliography_source` and `replace_bibliography_source` (Native only). After the redundant declarations are removed, each part equals the predecessor's, or differs only in where `xmlns:r`, `xmlns:w` or `xmlns:b` sits (A14). Add, replace, remove and `set_bibliography_options` on a collection that starts with a byte order mark move from an atomic refusal to a save (A11, A12), a correction. Patch level. Outside the hash harness (Hash harness).

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Generated mail merge settings declare only what their parent scope lacks | `set_mail_merge_package`, Python `Document.set_mail_merge_package`, second calls, and the settings part of each `mail_merge`, `mail_merge_sections`, `mail_merge_rich` and `mail_merge_sections_rich` output | `element_inner_scope`, `placed_merge_element`, `close_used_namespaces` | `settings.xml` bytes, every part scanned, reopen, `mail_merge_package` read back |
| Recipient children declare nothing their root holds | Same | `encode_recipients` root | `recipientData.xml` bytes, reopen |
| Authored and replaced source elements declare only what their parent scope lacks | `add_bibliography_source`, `replace_bibliography_source` | `place_source_xml`, `close_used_namespaces` | `customXml/item1.xml` bytes, reopen, `bibliography_sources` read back |
| Source offsets are physical | `add_bibliography_source`, `replace_bibliography_source`, `remove_bibliography_source`, `set_bibliography_options`, `bibliography_sources` | `SourceXml::parse` | the collection part with and without a byte order mark |
| Unchanged | `remove_mail_merge_package`, settings model writes, `add_custom_xml_store`, prepare, WASM, CLI | No generated element, or no call into the changed writers | Whole binary outcomes, controls |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `set_mail_merge_package(&mut self, options: MailMergePackageOptions) -> Result<()>` | Generated `w:mailMerge` and `w:odso` children are bare under a scope that binds `w` to WordprocessingML. `r` is declared once per top-level generated element that uses it and whose parent lacks it. The thirty `fieldMapData` slots and their children are bare | `field.rs:4664`, `:23387-23825` | A1 to A5 |
| Existing `w:odso` that binds `r`, or binds `w` or `r` elsewhere | Generated `w:src` and `w:recipientData` are bare under its own `r`. Under a foreign binding each generated child declares the OOXML one | `rebuild_odso`, `:23519` | A4, A13 |
| `recipientData.xml` | Root declares `w`, children bare | `encode_recipients`, `:22229` | A1 to A3 |
| `add_bibliography_source(&mut self, source: &BibliographySource) -> Result<()>` | `b:Source` bare under a root binding `b`, and declaring `b` once under an `ns0`, default or foreign-`b` root | `bibliography.rs:1926` | A6, A13 |
| `replace_bibliography_source(&mut self, source: &BibliographySource) -> Result<()>` | Appended members and replaced contributor values declare `b` only where the source or role node's scope lacks it | `:1648`, `:1958` | A7, A13 |
| Collection with a byte order mark | add, replace, remove and `set_bibliography_options` save with the mark retained | `SourceXml::parse`, `:475` | A11, A12 |
| Namespace correctness | Every part of every package: element and attribute prefixes and `mc` tokens resolve, and no `w`, `r` or `b` name resolves outside its OOXML namespace | `DESIGN/probes/fx340_probe.rs` `unresolved` and `foreign` | A15 |

## Dependency readiness

Current claimed implementation consumes actual F-X334 source8497011c and LOCAL provider checkpoint6221ac5d. Both are ancestors of F-X340 claim Base bcb5d002311c2ce1c6d6cbded71a01360340559a. The following prototype composition is historical design evidence, not the current worker source or a substitute for its actual checks. Final provider riders remain pending.

The backlog declares `**Depends on**: F-X334` (`docs/hld/14-development-backlog.md:9654`). F-X334 revision 4 is approved at 0e1befe0 after adopting the zero-defect, zero-smell pass 3 wording corrections. Its product prototype remains 31e77a05/b6ff6755/dd964f21, which this design composes on canonical 353320b4. At that design checkpoint, actual F-X334 implementation and provider completion remained pending. F-X320, which F-X334 depends on, is integrated there (2523a3af). F-X340 reuses F-X334's `namespace_scopes_at` and `xml_fragment_with_namespaces` by name and signature, and F-X334 revision 3's byte order mark displacement in `namespace_scopes_at` is the reason `SourceXml` must hand it physical offsets (D1). F-X340 edits `bibliography.rs` after F-X334's `ensure_bibliography_style` and `merge` changes, at disjoint lines. F-X340 cannot be claimed until F-X334 is integrated, and at claim re-pins both files by content and reruns RED and GREEN on the integrated Base. If F-X334's contract moves `namespace_scopes_at`, F-X340 follows it by name.

Drift from revision 1, as the reviewer measured and this revision confirms:
- Revision 1's Base was 9eeeec64 plus the F-X320 revision 5 prototype and F-X334 revision 2. Since then 2523a3af integrated F-X320 (`document.rs` 070bdd12, `comments.rs`, both test binaries, `test_core.py`), and F-X334 moved to revision 3. `field.rs` and `bibliography.rs` are unchanged on canonical since 9eeeec64.
- `f340-proto.diff` applies to this Base without conflict. Its mail merge hunks land 5 lines earlier, and its helper hunk 7 lines later (`close_field_result_namespaces` moves from `:9752` to `:9759`).
- Measured effect: none on revision 1's numbers. On this Base and prototype the 17 revision 1 legs give the same lines as `logs/base-probe.log` and `logs/proto-probe.log`, apart from the added `foreign` field (`DESIGN/logs/r2-base-probe.log`, `r2-proto-probe.log`).

F-X347 (settings writes under a group that rebinds `w`) is registered after F-X340 and moves FW2 and FV2 (A16).

## Acceptance criteria

Fixtures are the probe's, written by the new test with public API only. Producer parts go in through `OpcPackage` (settings roots for M4, M5, M7, FR1, FW1 to FW3, FV2 and BM1 to BM4, and the collection part for BS0 to BS7, FB1 to FB3 and DB1 and DB2, set after `add_custom_xml_store`) or `add_custom_xml_store` (the Word-style `ns0` collection for S2 and S4), as existing tests do. "BOM" marks a part that starts with a UTF-8 byte order mark. Each leg reduces to one string: the outcome, then every saved XML part's name, byte length, sha256 prefix, redundant declarations, unresolved names and foreign-name count. One `assert_eq!` compares the vector. Values are from `DESIGN/logs/r2-proto-probe.log`.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | M1 | `settings.xml` 2356 44431208 and `recipientData.xml` 207 cd8fe45f, nothing redundant, unresolved or foreign | Mail merge authoring | `mail_merge_and_source_parts_declare_only_namespaces_their_position_lacks` in `crates/rdocx/tests/integration_test.rs`, after the F-X290 mail merge tests | none |
| A2 | M2 and M3 | 2634 c18a15ff with `recipientData.xml` 315 57aff12f, and 2506 2b2c252a with 211 b43b2744, clean | Embedded source, every text setting, second call | Same test | none |
| A3 | M4 and M5 `w` and `ns0` | 2439 31f63e9a, 2492 5e7d0f9b and 2589 6b6b345e, clean | Producer settings roots, the existing-odso rebuild | Same test | none |
| A4 | M7 | 2388 317c2539, clean, generated `w:src` and `w:recipientData` bare under the odso's own `xmlns:r` | Odso scope | Same test | none |
| A5 | M6 | 277 c5433ebf on both trees | Removal, control | Same test | none |
| A6 | S1 and S2 | `customXml/item1.xml` 808 128d8e8c and 1001 f39970d7, clean. S2's `b:Source` declares `b` once | Source add | Same test | none |
| A7 | S3 and S4 | 647 60e8f556 and 1174 a8cff055, clean | Source replacement, appended and contributor edits | Same test | none |
| A8 | O1 to O4 and S5's removal | O1 to O4 byte-equal on both trees. S5 454 40a1584d, clean | Controls | Same test | none |
| A9 | BM1 to BM4 | `settings.xml` 2396 aa894fa7, 2477 4f102f7c, 2504 ca2111e2 and 2426 4c5c34ae, each with `recipientData.xml` 207 cd8fe45f, clean | Settings parts with a byte order mark | Same test | none |
| A10 | MM1 | `mail_merge` output 0: `settings.xml` 2501 f5ca3a3c and `recipientData.xml` 207 20842e0b, clean | `Document::mail_merge` outputs | Same test | none |
| A11 | BS1 to BS4 | Each saves with the mark retained, clean: BOM 873 f2539bfc and BOM 1004 5ca265eb (add, `b` and `ns0` roots, the `ns0` leg's `b:Source` declaring `b` once), BOM 867 81197881 and BOM 598 dcee8624 (replace, `ns0` and `b` roots). The Base refuses each | Source add and replace on a collection with a byte order mark | Same test | none |
| A12 | BS6 and BS7, with BS0 and BS5 | BS6 BOM 207 b257a48d and BS7 BOM 503 0653ef14, where the Base refuses. Controls: BS0 reads one source and saves BOM 519 13bdb425 on both trees, BS5 595 473d2b21, clean | Source removal and style options on a collection with a byte order mark | Same test | none |
| A13 | FB1 to FB3, DB1, DB2, FR1 and FW3 | FB1 1025 86e00428, FB2 888 19b7ac86, FB3 888 4e33b13c, each `b:` name in the bibliography namespace. DB1 893 9050b976 and DB2 788 47b6bca5. FR1 `settings.xml` 2483 f1a58927 with `xmlns:r` on `w:dataSource` and `w:odso`, and `recipientData.xml` 207 20842e0b. FW3 4980 f0dbe8c1, `xmlns:w` of WordprocessingML on `w:src`, `w:recipientData` and the thirty `w:fieldMapData`, under the odso that binds `w` elsewhere. All clean, nothing foreign | Foreign and default bindings | Same test | none |
| A14 | Every saved XML part of every leg, 499 parts | After removing redundant declarations from both trees, 477 parts are byte-equal, and 16 `settings.xml` parts differ only in where `xmlns:r` and `xmlns:w` sit (`r` moves after `r:id` or up to `w:odso`): M1 to M5, M7, MM1, FR1, FW2, FW3, FV2 and BM1 to BM4. The other 6 are BS1 to BS4, BS6 and BS7, which the Base refuses to change | Only declarations change | `DESIGN/probes/strip_compare.py`, `DESIGN/logs/r2-strip-compare.log` | none |
| A15 | Every saved part of A1 to A13 | Nothing unresolved and nothing foreign | Namespace correctness | Same test | none |
| A16 | FW1, FW2 and FV2 | FW1 refuses on both trees, `settings binds the reserved w prefix to a foreign namespace`. FW2 and FV2 are pinned at today's behaviour: `settings.xml` 2558 ddc13ddf with 4 foreign names and 3146 143a3cb5 with 12, nothing redundant, every foreign name written by the settings model under the `ns0:mailMerge` that binds `w` elsewhere (F-X347). F-X340's generated `w:dataSource` and `w:odso` there declare WordprocessingML `w` | Residual, moved by F-X347 | Same test | F-X347 |
| A17 | Existing controls | Whole `integration_test`, `regression_test` and rdocx lib outcomes equal to the Base | Every other consumer | Test plan | Final gate |

Semantic predecessor RED: A1 to A4, A6, A7, A9, A10, A13 and S5 (redundant declarations), and A11 and A12's BS1 to BS4, BS6 and BS7 (refusals). A5, A8's O legs, BS0, FW1 and A17 are controls equal on both trees, and A16's FW2 and FV2 change only in redundant declarations. The new test uses only public API present at 353320b4, so it compiles on the Base.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Every generated element, scopes that bind its prefix | No declaration | The scope ignored, every used binding declared on each top-level element (N1: 22 legs: M1 to M5, M7, S1, S3, S5, MM1, FR1, FW2, FW3, FV2, BM1 to BM4, BS1, BS4 and BS5. S2, S4, the `ns0`, default and foreign-`b` collections and the controls need every declaration they keep) |
| C2 | Several top-level generated elements under an `ns0` collection | Each declares `b` | Only the first top-level element closed (N2: S4, BS3 and DB2, each refusing with `unbound namespace prefix b`, FB2 and FB3, one `b:` name foreign each, and FW3, 101 foreign names) |
| C3 | Text settings beside relationship elements | `r` only where used | Every available binding declared where missing (N3: M2, M3, M4, M5 `w` and `ns0`, M7, MM1, FR1, FW3, FV2 and BM1 to BM4, the legs that generate text settings beside relationship elements) |
| C4 | Existing `w:odso` that binds `r` | Generated relationship children bare | The odso's children placed with the `w:mailMerge` scope (N4: M3, M7, BM4 and FW3, whose existing odso declares `r` itself or binds `w` and `r` elsewhere) |
| C5 | Synthetic `w:odso` | One `xmlns:r` on the odso | Its children closed separately, repeating `r` under the odso (N5: M1, M2, M4, MM1, FR1, FW2, FV2, BM1 and BM2, the legs that write a synthetic odso) |
| C6 | Valued elements in settings and recipient data | Bare | `push_valued_element` keeps `xmlns:w` (N6: M1 to M5, M7, MM1, FR1, FW2, FW3, FV2 and BM1 to BM4) |
| C7 | Source placed under a root that declares `b` itself | Bare | The scope at the node's start, missing the node's own declarations (N7: S1, S3, S5 and BS1, whose collection root declares `b` itself) |
| C8 | Replaced contributor under an `ns0` role node | Declares `b` once | The value spliced bare (N8: S4, BS3 and DB2, each refusing with `unbound namespace prefix b`, and FB2 and FB3, 5 `b:` names foreign each) |
| C9 | Authored source elements | Bare | `source_element` keeps `xmlns:b` (N9: S1 to S5, BS1 to BS5, DB1, DB2 and FB1 to FB3) |
| C10 | Controls M6, O1 to O4, BS0, FW1 | Equal on both trees | Any rewrite of a part that needed none |
| C11 | A prefix bound to a foreign namespace at the placement: collection root, source node, settings root, odso | The OOXML binding declared | The prefix-only rule, a binding counted as held whenever the scope binds the prefix (N10: FB1 to FB3, FR1 and FW3, the five legs pass 1 named, with 14, 7, 7, 3 and 108 foreign names and nothing redundant or unresolved, and FW2 and FV2, whose generated `w:dataSource` and `w:odso` then land in the foreign `w` too (112 and 128 foreign names against the residual 4 and 12)) |
| C12 | A collection that starts with a byte order mark | Source mutations save | Reader offsets without the displacement (N11: exactly BS1 to BS4, BS6 and BS7. BS1 to BS4 refuse with `field result offset is inside an XML token`, revision 1's error, and BS6 and BS7 with the Base's. No other leg moves) |

Omitted axes. The removal paths generate nothing. A settings root without `w` is not reachable through public API, because `ensure_fixed_word_prefix` declares `w` on the root before any mail merge child is spliced (M4, M5 `ns0`), and a root that binds `w` elsewhere refuses (FW1). A nested group that rebinds `w` is covered (FW3, and FW2 and FV2 as residuals). The byte order mark is covered for both target parts (BM1 to BM4, BS0 to BS7). The Python binding reaches `set_mail_merge_package` only through the Native route that A1 to A4 cover.

## Rejected alternatives

- Declare `r` on the settings root. Word does, but that changes the settings source writer's root policy in `rdocx-oxml`, for every settings edit (Q-F340-2).
- Close every generated element with F-X334's `close_field_result_namespaces`. It declares a fixed set on each top-level element, so `r` would land on `w:query` and the text settings.
- Close generated bytes inside `splice_children`. Its replacements include retained odso shells from the removal path, whose bytes must not gain declarations.
- Strip the declarations of retained producer elements. HLD 04 promises that namespace scopes of unmodeled members remain preserved (Q-F340-3).
- Count a binding as held when the scope binds its prefix at all. A prefix bound to another namespace would then leave generated names in that namespace (N10).
- Correct the offsets only in `place_source_xml`. The Base's own splices read the same offsets and refuse the same collections, so the reader is the one place to fix (D1).

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `mail_merge_and_source_parts_declare_only_namespaces_their_position_lacks` in `crates/rdocx/tests/integration_test.rs`, after the F-X290 mail merge tests, porting the probe's 40 legs with its every-part redundancy, namespace and foreign-name scans as private helpers | A1 to A16 |
| local scoped | regression | Predecessor: claim Base with the new test only, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test integration_test mail_merge_and_source_parts -- --nocapture` | RED as stated, observed by the probe on this Base (`DESIGN/logs/r2-base-probe.log`) |
| local scoped | regression | Fixed source, same command | GREEN, observed by the probe (`DESIGN/logs/r2-proto-probe.log`, `r2-legdiff-base-proto.log`: 33 of 40 legs move, M6, O1 to O4, BS0 and FW1 equal) |
| local scoped | regression | Strip comparison and re-update, `DESIGN/probes/strip_compare.py` over the two dump sets and the probe's re-update mode over the Base's saved packages | A14, and every Base output of the M and S legs and MM1 authored again on the prototype: all 14 succeed with nothing unresolved and nothing foreign, generated elements clean, and only retained predecessor elements keep their declarations (an existing `w:odso` start tag, earlier authored sources), as Q-F340-3 decides (`DESIGN/logs/r2-reupdate-probe.log`) |
| local scoped | regression | Mutants N1 to N11 as `DESIGN/proto/mutants340/apply_mutant.py` (revision 2) applies them, run by `run_mutants.sh` in two exports on a fresh copy of the prototype sources each time, sha256 per mutant (`DESIGN/logs/r2-mutants/mutant-shas.txt`) and a verified restore (`chain.log`) | Each RED exactly on the legs C1 to C9, C11 and C12 name, observed against `DESIGN/logs/r2-proto-probe.log` with `legdiff.py` (`DESIGN/logs/r2-mutants/N*.legdiff`), every set distinct, and both exports restored to 693eef7d and 75a43100 (`chain.log`) |
| design closure | regression | Whole `integration_test`, `regression_test` and rdocx lib outcomes, Base and prototype | Revision2 rdocx lib:1218passed/13ignored on both, equal per test. Original integration runs:591passed/8ignored and the same2export-environment failures on both. The previously interrupted regression comparison is now complete under opt-level1:2533passed/0failed/7ignored on each, all2540per-test outcomes equal. Base is the authenticated F-X334 independent prototype run, source closure870f7d0d, with358inputs checked and only this story's two intended source differences. Exact proof is /private/tmp/s961-f340-codex-design/logs/REGRESSION-COMPARISON.json. Revision1 results remain historical, and no final native or full-union acceptance is claimed |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass. Observed on the prototype in a restored mutant export with the probe example removed (`DESIGN/logs/r2-proto-fmt-clippy.log`): `cargo fmt --all --check` and clippy both exit 0. Revision 1's four F-X320 formatting lines are gone with F-X320 integrated |
| final sprint | risk rider | `/verify --full` with the hash harness, the Python suite and the CLI tests | Pass, harness unchanged |

Test gate: regression. No external oracle is promised.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the bibliography source paragraph: after "No-op source replacement retains identical source bytes." add "Authored and replaced source elements declare the bibliography namespace only where their parent's scope does not bind it to that namespace, once on each placed element, and retained producer elements keep their own declarations. A collection part that starts with a byte order mark is edited at its physical offsets and keeps the mark."
- `docs/hld/04-opc-and-packaging.md`, the mail-merge package paragraph: after "Identical bytes do not publish." add "Generated settings and recipient elements declare only the bindings they use that their parent's scope lacks, a binding counting as held only with the same namespace, once on each placed element."
- `docs/hld/10-bindings-spec.md`: none. Its mail merge and bibliography paragraphs describe the API, not the bytes.

## Risk routing

- **Serializer output change in a published crate**: saved bytes of `set_mail_merge_package`, the `mail_merge` family's outputs, `add_bibliography_source` and `replace_bibliography_source`. Exact bytes per leg, the every-part scan, the strip comparison (A14), the whole binaries (A17). Final `/verify --full` with the Python suite.
- **XML placement and namespace correctness**: the inner-scope rule, the used-prefix rule, the same-namespace test against foreign bindings (FB1 to FB3, FR1, FW3), default namespaces (DB1, DB2), the `ns0` collection and settings legs, physical offsets in a part with a byte order mark (BS1 to BS7), mutants N2, N4, N7, N8, N10 and N11.
- **Shared semantic behavior with multiple consumers**: one helper behind four mail merge helpers and five source writers, and one reader behind every source mutation, each mechanism with its own mutant.
- Not triggered: no unit, layout rule, crate edge, trait, generic, module, file, flag or public signature.

## Hash harness

Expected unchanged. `scripts/hash_harness.py` runs only `crates/rdocx/examples/generate_all_samples.rs`, and `grep -nE "mail_merge|set_mail_merge|bibliography|add_custom_xml|recipient" crates/rdocx/examples/generate_all_samples.rs` finds nothing, so no sample holds an affected part. Observed: `python3 scripts/hash_harness.py --check` on the prototype reports "hash_harness: 49 entries match" (`DESIGN/logs/r2-proto-hash-harness.log`, which starts with the source hashes 693eef7d, 75a43100 and dd964f21). Any delta at implementation blocks.

## Implementation checklist

- [x] Claim after F-X334 integrates. Re-pin `field.rs` and `bibliography.rs` by content
- [x] Predecessor RED with the new test only, own target
- [x] Product: Approach 1 to 3, `SourceXml::parse` included
- [x] GREEN, then N1 to N11 with sha256 and restore
- [ ] Whole `integration_test`, `regression_test` and rdocx lib outcomes against the predecessor
- [x] HLD 04 sentences
- [x] Independent `/microscope` review
- [x] Labelled behaviour source commit f8bda06d, `F-X340, write source parts with needed namespace bindings`, with `Tests,` and `Harness, deferred to final sprint gate, expected unchanged` trailer lines

## Contract closure

Every promised operation has an entry point and an A-ID: mail merge authoring (A1 to A4), removal (A5), source add (A6), source replacement (A7), controls (A8), settings with a byte order mark (A9), `mail_merge` outputs (A10), source mutations on a collection with a byte order mark (A11, A12), foreign and default bindings (A13), only declarations change (A14), namespace correctness with the foreign-name check (A15), the residual legs F-X347 moves (A16), unchanged consumers (A17). The four helpers the backlog names and the source writers are inventoried by literal search, and the every-part scan finds no other writer of the class in the three target parts. Each mechanism has a mutant, the same-namespace test (N10) and the physical offsets (N11) included. One rule owner: `close_used_namespaces` over `element_inner_scope`. One offset owner: `SourceXml::parse`. No public operation is added. No cached projection, numeric rule or performance budget is involved: the added cost is one scope read and one fragment walk per placed fragment. Revision 2 was approved by the INT after independent contract closure below. Independent implementation microscope and final acceptance remain separate obligations.

## Findings outside scope

- **Settings writes under a group that rebinds `w` (pass 1 outside finding 1).** The settings model splices fixed-prefix `w:` children under a `w:docVars`, `w:mailMerge` or `w:compat` group without reading the group's own `w` binding, so they land in the foreign namespace and are lost on reopen. Registered as F-X347, after F-X340. FW2 and FV2 pin today's bytes (A16), and F-X347 moves them.
- **Bibliography source mutations on a collection with a byte order mark (pass 1 outside finding 2).** Folded into F-X340 as D1's fix (Q-F340-1).

## Open questions

Under the user's ruling that every open design question takes the drafter's or INT's recommendation, each row records the recommendation, and the INT's answer where given.

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F340-1 | F-X340 scope, inventory, A11, A12 | The backlog names four mail merge helpers and source authoring. The behaviour search finds no other writer of the class in `settings.xml`, `recipientData.xml` or the collection part, and two the backlog implies: the recipient children (`encode_recipients`, through `push_valued_element`) and the replaced contributor value. Pass 1 adds the physical offsets of `SourceXml::parse`, which `place_source_xml` consumes. Fold all three in (A) or stop at the named functions (B). Recommendation A, because they are the same helpers, the same parts and the offsets the placement reads | Answered A by the INT after pass 1, D1's fix included |
| Q-F340-2 | F-X340 Approach 2, A1 to A4 | Where `r` goes: once on each top-level generated element that uses it and whose parent lacks it (A), on each relationship element as now (B), or on the settings root as Word does (C). Recommendation A. B keeps two declarations where one serves. C changes the settings writer's root policy for every settings edit, a wider change than this story | Answered A by the INT after pass 1 |
| Q-F340-3 | F-X340 Approach, A3, A4, A14 | Keep retained producer declarations (A) or strip those that repeat their parent (B). Recommendation A, as F-X334 Q-F334-2. HLD 04 promises that unmodeled namespace scopes remain preserved | Answered A by the INT after pass 1 |
| Q-F340-4 | F-X340 size | Keep S. Two files, two helpers beside F-X334's, five lines in one reader, eleven mutants | Answered S by the INT after pass 1 |
| Q-F340-5 | F-X340 Test plan | Run the Python suite locally (A) or only in the final gate (B). Recommendation B. Python reaches `set_mail_merge_package` through the Native route, and its tests (`test_mail_merge_package_authoring_round_trips_public_api`, `test_mail_merge_package_snapshot_and_conversion_are_atomic`, `test_mail_merge_mappings_use_word_slots` in `test_core.py`) compare round trips and snapshots, not generated declarations | Answered B by the INT after pass 1 |

## Codex continuation, completed regression comparison

The custody HANDOVER.md was read before continuation. The earlier draft and every custody log remain unchanged. The missing regression check is now observed, completing this draft's named missing design reproduction before independent contract pass2. The draft now has a completed independent zero-finding pass 2 and F-X334 contract approval. At that design checkpoint, actual provider implementation and readiness remained pending.

The F-X340 prototype is693eef7d/75a43100/dd964f21 at its pinned353320b4 plus F-X334 revision3 Base. Its first default-profile regression attempt was stopped as a preserved partial, with no aggregate pass claimed. The complete successor used toolchain1.97.1, locked/offline/jobs2, RUST_MIN_STACK8388608, the pinned oracle PATH and TEST_OPT_LEVEL1. It passed2533tests with7ignored. The actual selected Cargo test profile hash6149052263147086101, features and rustflags equal the independent F-X334 prototype regression used as this story's Base, despite the unused DEV profile environment difference. No performance claim is made.

All358retained Base source/config inputs were checked against the fresh F-X340 prototype export. Only bibliography.rs and field.rs differ, exactly the intended prototype. All2540test outcomes are equal, including ignored reasons. The Base log is /private/tmp/s961-f334-codex-c3/proto-semantic-regression_test.log, artifact4dd7344f. The prototype log and complete source/artifact/log hashes, profile comparison and per-test outcomes are in /private/tmp/s961-f340-codex-design/logs/. The F-X334 live tree may run later mutants, so applicability uses its frozen closure manifest and identified completed binary, not that mutable tree.

No broader suite, hash baseline, public contract or final rider changes. At that continuation checkpoint, independent contract pass2 was still required before approval.

## INT approval, revision 2

The Codex INT approves this contract after independent pass 2 (.claude/reviews/F-X340-design-contract-pass-2.md) reports zero defects, zero smells and zero nitpicks, and F-X334's provider contract is approved at 0e1befe0. The prior findings are closed and the completed regression/source/profile comparison is independently authenticated. This status change claims no implementation, native result or full sprint qualification.

F-X343 is formally sequenced after F-X340 as the user directed. Its HLD dependency now names this provider as well as F-X334. The genuine LOCAL provider gate is the committed mail_merge_and_source_parts_declare_only_namespaces_their_position_lacks regression, actual claim-Base RED and fixed GREEN, affected namespace/foreign-name/retained-output controls and required local mutants, scoped formatting/clippy, and a zero-defect, zero-smell, zero-nitpick independent microscope. The design probe is not a substitute for executing that committed regression.

Only after actual integration and that local gate may the existing provider-prefix route set run/dependency status completed, with source integration an ancestor of the consumer Base. Keep this plan approved, all named final native, binding, schema, hash and full-union riders pending, and delivery ledgers untouched until actual final acceptance.

## Claimed implementation checkpoint

Actual work/f-x340-codex claim Base is bcb5d002311c2ce1c6d6cbded71a01360340559a. The worker acknowledges this approved contract and current workflow. All358claim inputs match actual F334 final before the new test. Small guarded eb882f75 hunks preserve F331/F337 and the exact full Q88 bibliography merge function, rather than overwriting product with old prototypes. Final field88669238 and bibliography96223a20 differ from Base, while document3d7a555d and templatef8c1710f remain exact. HLD04 receives only the two approved intent additions.

The genuine committed40leg/499part assertion has corrected claim-Base exit101 with exactly33of40leg blocks different. Its actual vector equals the original Base b1ece4a9 and its intended vector equals reviewed fixed299bc8eb. The first attempted helper nesting indented a multiline raw input by4spaces, changing15collection cases. That initial101 is invalid as a semantic discriminator and remains preserved separately. Corrected transport proves all16original raw input literals and expected vector byte-exact before compilation. No product change preceded corrected RED.

Fixed committed40GREEN, fresh shipping40, fresh strip477equal/16binding-placement/6previous-refusal parts and14reupdates actually match the reviewed vectors. Three existing F290 public consumers pass individually on both actual Base and fixed artifacts, six outcomes. All11full-product mutants have actual semantic RED on the exact historical leg sets, of sizes22,6,14,4,9,16,4,5,15,7,6. Every mutation restores358inputs exactly at the pre-lint test identity, and restored shipping40/committed40 are rebuilt successfully afterward.

First strict Clippy fails only the newly ported MM1 test's unused mut. Under an explicit bounded test-only lease, that one token is removed. The historical campaign's358input snapshot remains preserved at test59c626cf. Current test5b9ac2e2 changes only that binding's mutability. All357other inputs, all16raw inputs and expected299bc8eb remain exact. TEST-LINT-APPLICABILITY.json records this boundary, not a false claim that both full358input manifests are identical. Actual post-lint committed40GREEN and strict all-target/all-feature Clippy pass. Scoped all-target check, pinned fmt, prose,26adapters and diff checks pass. Cargo compile/test/check/lint commands use the exclusive worker target, locked/offline/jobs2 and Rust1.97.1 with stack8388608. DEV/TEST opt-level1 is semantic evidence only.

Evidence is /private/tmp/s961-f340-codex-implementation, with explicit invalid transport/selector/shell-progress attempts, original and corrected artifacts and logs retained. No first-pass full-green claim. Product/test/HLD writing has ended, with source leases returned to INT. Independent implementation microscope pass1 is clean at0defects0smells0nitpicks, reporta05fdfb2. Preparation is authorized by INT after that actual review. No integrated provider completion or final acceptance is claimed. Full binaries/A17, unchanged49hash entries, Python/CLI, schema/native/Word/oracles and final integrated sprint acceptance remain pending. No version/release choice or baseline rerecord follows.

## Prepared LOCAL provider handoff

The approved genuine LOCAL provider gate is satisfied by actual corrected33of40BaseRED, fixed40GREEN, the11precise semantic mutants and restored-source proof, the one-token lint applicability and final strict/scoped checks, plus independent implementation microscope pass1 at0defects0smells0nitpicks. The HLD04 impact is implemented in the reviewed snapshot. Source/test/HLD intent stays frozen. No Cargo gate is repeated for preparation.

The worker remains in-progress and this plan approved. INT may use the approved provider-prefix route only after actual integration and consumer ancestry, with its required metadata checks. Whole binaries/A17, hash49expected unchanged, Python/CLI, schema/native/Word/oracles, CI/three-host qualification and final sprint acceptance remain named pending debt. No shared delivery ledger or final plan completion is written here.

## Actual canonical provider-prefix checkpoint

The INT integrates reviewed sourcef8bda06d/handoffb1ca27db as2ca7ce3b. All three F340compile inputs equal the reviewed worker, newer F361document709f7324 stays unchanged and HLD04 equals current intent plus the exact reviewed additions. No semantic conflict. Actual canonical build0, artifact506b2d74, complete40leg asserting public regressionPASS, every358compile input unchanged. Build244.234s/test18.476s are orchestration provenance, not performance qualification. Reviewed status policy256tests2skipped0 actual95.205s.

The explicitly approved genuine LOCAL gate is satisfied and the provider-prefix checkpoint may set dependency state done/completed with cleared active owner, retaining this approved plan and all named final riders. F343and F347must claim an actual ancestor containing source2ca7ce3b. Final delivery ledgers and final plan completion wait for actual final acceptance. Completed policy passes256tests2skipped0, actual93.760s, receipt2a6371d9. No unrelated product/oracle repetition, baseline write or push.
