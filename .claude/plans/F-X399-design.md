# F-X399, Preserve relationship namespace context in imported paragraph sections

**Status**: approved
**Sprint**: S96.1
**Size**: M
**Depends on**: none

## Problem

Q-S961-INT-1218 records the existing imported-reference loss demonstrated by Native8. The PPr section branch at crates/rdocx-oxml/src/paragraph_properties.rs:967 supplies Word-only prefixes and separately complete owner bindings. CT_SectPr derives child scope from the former. Its namespace-qualified reference lookup cannot recover a relationship declaration omitted from that operand. The valid styles fixture produces empty reference vectors before writer execution. Independent readiness report08d85815 confirms this existing seam and distinguishes it from F357 producer observation.

## Spec reference

- docs/hld/04-opc-and-packaging.md, Checked Word operation source ownership, actual source namespace authority and preserved opaque XML.
- docs/hld/10-bindings-spec.md, Live Word sections and rich related owners, imported header/footer owner selection.
- docs/hld/12-testing-strategy.md, discriminating local regression and final integrated qualification.
- docs/hld/14-development-backlog.md, F-X399 and Q1218.

## Approach

Change only the existing PPr Start sectPr branch. It already obtains local_namespace_overrides(e, word_prefixes) and merged_owner_bindings(owner_bindings, local_bindings). After those existing successful calls, prepare a section-only Vec<String> from the current prefixes operand. For each actual sect_pr_bindings entry in effective order, remove the same bare alias and every encoded entry whose split_namespace_binding prefix matches. Push namespace_binding(prefix, URI), and add the bare alias only when URI equals W_NS. Pass this section-only operand into the existing CT_SectPr::from_xml_with_prefixes_owner_bindings_and_root call. Keep its owner bindings, root and consumer bindings unchanged.

This selects the narrow PPr boundary, rather than globally changing properties::word_prefixes_at or the section reader's other callers. Existing numbering::{namespace_binding, split_namespace_binding} supply the concrete encoding. No new helper, public API, module, trait, generic or parser is required. The section reader's existing word_prefixes_at applies each reference child's real local override and restores parent scope for the next sibling. Incoming bare Word aliases survive only when no actual contrary binding replaces them. An unprefixed attribute never inherits the default namespace.

Do not derive read authority from consumer bindings, destination declarations or literal r/w names. No new Source reads, receipts or limits. Existing declaration decoding and error order remain before the enriched operand is built. Preserve raw_owner_bindings, page-number handling, unknown root attributes, opaque children and writer schema order. Metadata observation records only actual successful assignments, with its existing failure disposition.

## Consumer map

| Rule | Entry points and outputs | Provider and caller context | Lifecycle compared |
|---|---|---|---|
| Imported paragraph section references | CT_Styles::from_xml defaults/style PPr and CT_PPr reader | Actual supplied owner bindings plus sectPr declarations | Parse typed references before any setter, ordinary write and reopen |
| Main-document section break | CT_Document::from_xml through paragraph PPr | Package main-part source scope | Imported reference ID/type/order, ordinary save/reopen |
| Direct section control | CT_SectPr::from_xml_fragment_checked | Existing full root scope, unchanged provider | Same qualified references, negative namespace partners |
| Final body section | Existing body-to-SectPr consumer | Existing rich prefixes, unchanged implementation | Same-source reference agreement and unchanged source custody |
| Native section story consumers | Document::from_bytes and existing Document.sections/section reads | Parsed section references retain actual relationship IDs | Correct effective header/footer owner with admitted package references |
| Python consumers | Existing binding delegates to Native section model | No binding or stub change | Installed and native consumer checks in final union |

Styles/PPr fixtures prove admitted parser behavior, not schema validity of every synthetic styles placement. The final native package fixture uses a schema-valid paragraph section break and actual header/footer relationships. No rendering or Word parity is inferred from an internal round trip.

## Behavior contracts and evidence

| Surface | Required behavior | Existing source | Discriminator |
|---|---|---|---|
| Qualified headerReference/footerReference | Preserve ordered IDs and default/first/even type using the actual relationship URI | CT_SectPr reader and attribute_in_namespace | A1/A2 |
| Missing or foreign namespace | Retain existing omission/error behavior, never recognize a lexical r alias alone | Existing section reader lookup | A3 |
| Source and errors | Preserve unknown bytes and existing mandatory reader errors, no additional model read | Existing PPr/SectPr calls and raw owners | A4 |
| Existing API | Signatures, numeric conversions, authored setters, clearing and handle rules unchanged | Existing Native and lower types | A5 |

No numeric or collection API is added. Absence remains an empty reference vector where the existing reader does not recognize a qualified ID. Repeated parsed references retain current vector order and existing downstream duplicate/refusal policy. This repair does not add or relax admission for malformed XML or invalid relationships.

## Dependency readiness

Formal dependencies are none. F357 owns overlapping reader files now. No claim or implementation until its source lease ends and the integrated source is reconciled. A clean producer test with authored HdrFtrRef values does not complete this reader repair. Read current branch/status, both execution tables, this plan, latest review and progress before claim.

## Acceptance criteria

| ID | Input | Expected observation | Consumers | Local test | Final evidence |
|---|---|---|---|---|---|
| A1 | Original Native8 relationship declaration on sectPr | Actual imported header and footer vector1, literal IDs and types before any mutation | Styles/PPr | section_relationship_scope_from_paragraph_properties | Hash union |
| A2 | Inherited and child-local aliases with zero/one/many references | Exact ordered ID/type vectors across callers, child scope ends at its boundary | Styles/PPr, main document, direct section | Same existing lower module test and existing Native integration carrier | Installed/native section package checks |
| A3 | Missing, foreign, unqualified and locally shadowed IDs | No false reference. actual shadow affects only its child, later valid alias restored | Same readers | Namespace negative matrix | Final full suite |
| A4 | Raw namespace spellings, unknown attributes/children and section change payload | Unmodelled bytes preserved through existing ordinary write/reopen. real old errors stay authoritative | PPr and section readers/writers | Source/error controls in existing lower test module | Hash and schema union |
| A5 | Schema-valid package section break with actual header/footer relationships | Existing Native section consumer targets the original owners/IDs after open/save/reopen | Native and bindings | Existing integration entrypoint module | Word16.115 and installed final union, pending actual execution |

## Test matrix

| Case | Modes | Expected result | Wrong implementation rejected |
|---|---|---|---|
| Original local relationship binding | Canonical r, alias rel, actual styles/default PPr | Imported1/1 before setter or serialization | Authored-reference surrogate |
| Ancestor inheritance | Alias declared at styles/PPr or main document | Same literal ID/type/order | Section-local-only fix |
| Child-local override | Parent foreign alias, one child actual relationship URI | Only that actual child is recognized | Lookup using parent scope only |
| Child shadow and restoration | Parent valid, first child foreign, following sibling valid | First omitted, following original binding restored | Leaked child scope or literal r guess |
| Expanded attribute identity | Missing binding, foreign same-local ID, unqualified ID, default relationship namespace | No false ID recognition | Default namespace applied to unprefixed attribute |
| Word element selection | Actual Word alias alongside foreign lexical w | Only genuine Word elements modeled | Broad bare-alias widening |
| Reference collections | Absent, one, multiple default/first/even header/footer refs | Current source order and exact types | First-only or swapped header/footer |
| Preservation/error | Opaque/root attributes, local entities, retained change, existing malformed decoder cases | Exact protected bytes and actual original failure disposition | Cleanup or newly reordered reader |
| Native owner lifecycle | Genuine package owners, open/save/reopen, unchanged direct/body section controls | Same target part and reference IDs, no spurious owner creation | Model-only result disconnected from package |

Use bounded combinations rather than a Cartesian product. Rendering metrics and unrelated numbering/property families are unchanged. A local relationship namespace correction cannot establish external Word behavior or replace the final native package checks.

## Rejected alternatives

- Globally replace the property prefix helper, which would broaden unrelated scalar reader semantics.
- Hardcode r or treat lexical prefixes as namespace evidence, which fails aliases and local shadows.
- Change only the producer test to author references, which leaves imported references missing.
- Add a second XML/model parse or public context API, which is unnecessary for existing supplied owner facts.

## Test plan

**Test gate**: regression.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local scoped | RED/GREEN | section_relationship_scope_from_paragraph_properties in existing lower test module | Original valid imported vectors fail on old product and pass after context forwarding |
| Local scoped | Consumer regression | Existing Native integration carrier case for imported paragraph section references | Actual source IDs and owner targeting through open/save/reopen |
| Local scoped | Preservation | Same lower matrix and existing direct/body section controls | Scope shadow, ordinary XML, raw custody and first errors |
| Local scoped | Static gate | cargo check, affected fmt/clippy, prose and /verify --scoped F-X399 | Actual applicable feature floor |
| Final sprint | Hash | scripts/hash_harness.py --check | All49 immutable baselines, reviewed expected delta reconciliation |
| Final sprint | Native/schema | Existing Word16.115 and schema qualification union with schema-valid section fixture | Actual application acceptance, pending execution |
| Final sprint | Bindings/full | /verify --full and installed section consumers | Actual integrated result, no per-worker whole suites |

Use pinned Rust1.97.1, --locked --offline --jobs2 and stack8388608, a unique target and the sequential compiler lane. Tests go into existing modules/carriers, not a new linked test file. Apply independent full microscope until zero defects, smells and nitpicks. No full gate is claimed by this draft.

## HLD impact

- docs/hld/04-opc-and-packaging.md
- docs/hld/10-bindings-spec.md
- docs/hld/12-testing-strategy.md
- docs/hld/14-development-backlog.md

## Risk routing

Shared semantic behavior across consumers and namespace/scope: apply the consumer and zero/one/many/local-shadow matrix and same-source lifecycle checks from differential-testing. XML handling: preserve actual source authority and schema order, retain unknown bytes and existing malformed-input behavior. No new raw-input API or placement operation. Public API unchanged, with an intentional imported-model behavior correction. Final hash, native/schema and installed consumer riders join the existing integrated union once.

## Hash harness

This intentionally recognizes previously omitted imported references. Outputs containing that exact PPr namespace-loss pattern may retain additional header/footer reference children and downstream owners. Do not promise byte identity for affected inputs. Before committing the behavior fix, inventory the49 baseline inputs for this pattern and record exact expected affected entries and deltas, or explicitly prove none contain it. Preserve every baseline. A surprising delta blocks integration and receives source attribution, never a rerecord.

## Implementation checklist

- [ ] Independent contract closure and approval, with actual current source facts.
- [ ] Reconcile F357 integration and obtain exclusive overlapping source lease.
- [ ] Add actual imported-reader RED, keeping Native8 evidence separately attributed.
- [ ] Forward effective section-only bindings with existing helpers.
- [ ] Run all discriminators and actual Native owner lifecycle.
- [ ] Update listed HLD current intent and hash applicability inventory.
- [ ] Independent full microscope, meaningful sensitivity and scoped gate.
- [ ] Prepare, integrate and retain all final riders.

## Open questions

| ID | Affected rows | Decision | Status/source |
|---|---|---|---|
| Q-S961-INT-1218 | F399 A1-A5 | Preserve actual source relationship namespace context at the single PPr boundary | INT recommendation adopted under standing user ruling, contract closure pending |

No user product choice is outstanding. Independent review must check concrete scope construction, caller coverage, preservation/error order and baseline applicability before approval. This draft grants no source implementation or runtime.

## Independent contract closure

Independent contract pass1 report2dcef33a reaches zero defects, smells and nitpicks. INT adopts and approves the bounded design under the standing user ruling. Subsequent punctuation-only prose corrections preserve its semantics. No implementation or runtime is authorized before the F357 source-ownership barrier is satisfied. Final applicability inventory and all actual acceptance gates remain due.


## Baseline-input inventory, 2026-11-28

INT adopts independent baseline-applicability pass1, report34dfa88d4abfd4445e371ab144bcb63f135a08daee4e544dfeaa97a50d0ac17d, zero defects, smells and nitpicks. All49 entries map to seven samples with seven observations each. The21 selected XML digest or absence entries in the existing packages match immutable manifesta15fbb00. Their paragraph sections contain no header/footer references. The17 qualified references are in direct body sections outside this repair. All56 available Word XML parts were inspected without finding the affected paragraph-section pattern. Current generator source authors fresh Documents and section breaks, with no imported DOCX fixture route.

This is static source and historical input applicability. Thirty-five raw entries were checked, fourteen PDF structural fingerprints were inventoried without recomputation, and no generator or harness ran. Reconcile the cited generator, harness and actual integrated source identities before the behavior commit. No future zero-delta theorem or final hash pass follows. The F357 overlapping source-lease barrier and every local/final acceptance requirement remain.
