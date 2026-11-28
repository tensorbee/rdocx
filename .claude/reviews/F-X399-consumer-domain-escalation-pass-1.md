# F-X399 consumer-domain escalation, pass 1

Defects: 1 fixture/domain mismatch, Q1295. Smells: 0. Nitpicks: 0. The fixed2 named-style rejection is an existing supported-domain boundary before F399's changed section call, not evidence for a second shipping repair. Recommendation below is a coherent bounded test-domain adaptation, not a source patch or an executed candidate.

## Actual evidence and first frontier

Read the approved sole F399 plan, its Q1292/Q1293/Q1294 rulings, actual worker tests and ended OLD report12c662e5 and fixed-roundtrip report959f65b2. Worker-relative paths below are under `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x399-codex`. Inspected only completed fixed2-lower files, current ordinary reader/writer code and the existing test carrier. No target, compiler or other runtime was accessed.

PPr is exact `deffb23636003c3861081c13c26af992e48691ffa720257f42922b61e674c695`. Saved fixed2 build JSON records build-finished=true and no compiler errors. The selected lib-test artifact record identifies rdocx-oxml and actual `src/lib.rs`, SHA `31885de109921203241b8598326194803635f62c4f0e00874ab5ec01c8fd490c`. Saved body results record exit101, and the actual footer is one failed test. This is saved completed evidence, not a claim that a missing whole runtime manifest or unrecorded child receipts were authenticated.

Actual stderr `.claude/scratch/F-X399-fixed2-lower-body-1.stderr:2` through`:3` fails at PPr4425 on CT_Styles::from_xml, InvalidValue `xmlns:w conflicts with the fixed style writer namespace`. The first section_local/defaults import and ordinary-reopen header/footer assertions preceding that call have passed. Exactly one of50 placement/case pairs completes its two epochs, the next named-style import fails, and the remaining48 pairs never start. The final completed50 marker is not reached. Separate preservation/error, styles producer, unchanged direct/body and Native checks remain unvisited in fixed2. No complete current matrix or Native result is inferred.

The body stdout hash is `f882da14a186bdd4fa7addde806e5f735a00448068390a0df572a80ad138228d`, stderr `edd0a467888a8119311b518894e22c9a2171c575669ae2a8326b7eab65a7f2f4`. Historical OLD missing-reference and x-root failures remain separate genuine observations, not replaced by this setup failure.

## Q1295, one shared root violates the named Style domain

`crates/rdocx-oxml/src/paragraph_properties.rs:4414` builds every case root with actual q=Word but w=urn:foreign. At `:4425` it uses this same root for both defaults and a named Style. A later foreign_binding row also puts r=urn:foreign on that root.

CT_Styles::from_xml dispatches named Style at `crates/rdocx-oxml/src/styles.rs:7221`. CT_Style's existing reader immediately runs `reject_conflicting_style_prefixes` and `reject_conflicting_style_bindings` at `:4136` and`:4137`, before its child loop and before parsing PPr. The guards at `:7621` and`:7688` explicitly reject conflicting canonical w/r bindings on the Style or inherited at that boundary. They protect the existing fixed style writer contract. The styles production diff is empty in F399, apart from a test update elsewhere. F399's only shipping change is the later PPr Start-sectPr enrichment at PPr1283 onward, so this rejection precedes the repaired call.

Defaults use a captured CT_DocDefaults path at styles7212 instead of those named-Style guards. That explains the first default success without proving universal admission for the named Style. A q Word alias does not override an explicit foreign w or r at the named Style's supported boundary. The current matrix implicitly demands broader Style admission than the approved one-PPr-branch repair.

## Five consumer domains and ordinary parent context

| Placement | Actual admission path | Ordinary write/reopen requirement |
|---|---|---|
| defaults | CT_Styles captures docDefaults, then its PPr and actual sectPr | Extracted CT_SectPr uses the ordinary canonical writer. It needs a proper Word and relationships parent on reopen. First actual case now passes. |
| named style | CT_Styles to CT_Style, fixed canonical w/r header/inherited guards, then captured PPr | The Style boundary must remain admitted before reaching F399. Later extracted-section writing has the same ordinary parent requirement, not a new Style grammar. |
| paragraph document | CT_Document to paragraph PPr to the changed observed sectPr call | Actual document owner and local PPr/section scopes decide import. Normal document writing supplies canonical parent bindings. |
| direct section | CT_SectPr::from_xml_fragment_checked with actual complete root scope | Unchanged control bypasses the PPr fix. Ordinary fragment output is not a standalone namespace-complete document. |
| final body section | CT_Document direct-body section path | Unchanged rich-scope control bypasses the repaired PPr branch. It must agree with the same reference semantics. |

The matrix currently extracts a section from each placement, then writes that CT_SectPr and reopens it in a handcrafted document at PPr4475 through4490. This tests common section ordinary-write behavior after different admitted imports, not full styles/defaults-container serialization for every placement. Do not relabel it as five complete container save/reopen paths. The separate Native package lifecycle remains mandatory and unrun here.

Existing ordinary CT_SectPr Publication selects canonical w and r outside Source/scoped context at `crates/rdocx-oxml/src/document.rs:12802` through`:12832`, and writes header/footer IDs with that qualified relationship prefix. Actual attribute lookup at `:14200` requires the real URI of the same attribute prefix, never the default namespace for an unprefixed attribute. Q1294's canonical-r parent repair is therefore confined to ordinary-output reconstruction and must not be applied to original imported negative inputs. It changes no reader authority.

## Coherent bounded adaptation

Keep the ten logical cases and all five consumer obligations. Keep original import bytes for the four currently distinct non-Style domains, and preserve the original named-Style conflicting-root form as an explicit expected existing-error control. Do not globally replace foreign w/r bindings, drop negative rows or count an expected rejection as a preserved-reference positive.

For each named-style positive/negative reference counterpart, use an admitted Style/root boundary with q bound to Word and canonical w bound to Word. Do not add canonical r to original missing/foreign reference inputs. Place the original foreign w declaration on the actual q:pPr, below the Style boundary. For foreign_binding, move the original foreign r declaration there as well. Leave the original case-specific rel ancestor, PPr or section declarations and reference children in their selected relative scopes. At the actual sectPr and its children, the relevant effective q/w/rel/r bindings are then the same as the original case. The named Style header itself remains in its established supported domain.

This is callable through the current code: Style's guards finish before its child loop, then the actual PPr event and merged owner scope flow into the unchanged PPr reader. PPr's existing local scope and F399 section-only vector carry the subtree's actual effective bindings to the same observed CT_SectPr call. No new helper, decoder, reader or output policy is required. Require actual imported typed results before writing. This source-supported placement recommendation is not an executed guarantee of every later writer, and any new first error must be retained rather than patched speculatively.

Keep at least the original foreign-w named-style boundary as a strict expected InvalidValue control, plus the foreign-r boundary independently with w canonical, so the two old fixed-writer guards and their pre-PPr error priority remain visible. Preserve the original saved failed forms. Label these as existing admission controls, separate from the50 logical reference/lifecycle cells and from the genuine F399 OLD RED. Exact authored physical counts must be recorded after this layout is selected, not inferred from the old completed50 string.

The ten reference decisions stay unchanged: section_local one header/footer, ancestor_many ordered3/3, PPr inheritance1/0, child override1/0, child shadow/restoration1/1, missing binding0/0, foreign binding0/0, unqualified/default0/0, foreign Word elements with actual q positive1/0, absent0/0. Preserve literal IDs, enum types, order and zero/one/many. The PPr-local foreign w keeps the original foreign w element negative while q remains Word. Moving only foreign r below the Style boundary keeps that attribute negative in the actual section. No lexical prefix guess or default-attribute authority is introduced.

Preserve separate opaque x-root, unknown child/change payload, entity spelling and three existing mandatory-error schedules unchanged. Preserve actual Native schema-valid paragraph section and real OPC owners through lifecycle. No extra scope is selected for section root writer behavior or general styles admission. If ordinary serialization exposes a distinct unsupported namespace context, retain that existing error with a declared domain map and obtain Root disposition, rather than silently canonicalizing the imported model or weakening equality.

## Return

Q1295 is a fixture-domain escalation following two distinct earlier frontiers, not permission for a shipping second fix. Current fixed checks remain incomplete. No source patch, compiler, target, API, Source-origin/attribution or restricted operation occurred. Only this canonical report was written. Return control to Root for coherent plan/test disposition before another affected run.
