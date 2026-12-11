# F-X400 baseline applicability, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Static conclusion and scope

The current seven baseline generator routes do not reach the affected checked CT_SectPr adapter, directly or through their ordinary construction, save/reopen and rendering paths. This conclusion is stronger than the preliminary eight-example token scan because it inventories the adapter's production callers and the replacement method's incoming calls. It is a source-bound reachability conclusion, not a current generation result, future zero-delta theorem or final harness pass.

No generator, harness, PDF fingerprint, product, compiler, target, held tree or stopped investigation was run or inspected. Only this report was written.

## Exact baseline and generator mapping

`scripts/hash_harness.py:33` selects feature_showcase, proposal, quote, invoice, report, letter and contract. Lines42 through49 map each to three XML parts, one page PNG and three PDF observations. The immutable manifest has exactly49 entries, SHA `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`. There are seven input programs, not49 independent DOCX inputs.

The harness invokes only cargo run -p rdocx --example generate_all_samples at `scripts/hash_harness.py:319` through330. That example's concrete function-pointer registry at `crates/rdocx/examples/generate_all_samples.rs:40` names the seven ordinary generators. They construct fresh Documents at lines100,717,987,1233,1431,1682 and1839. Feature showcase's append at line667 uses another freshly authored Document, not a checked section replacement fixture.

All seven converge on export_all at generator line61: Document::save, deterministic page PNG and deterministic PDF, followed by HTML/Markdown exports outside this harness's49 observations. The prior F399 inventory `.claude/reviews/F-X399-baseline-applicability-pass-1.md` remains applicable as historical input evidence. Its generator, harness and manifest hashes match the current identities. It checked21 selected XML digest/absence entries and14 PNG/PDF byte entries, and inventoried14 PDF structural fingerprints without recomputing them. None of those operations is repeated or relabeled as fresh evidence here.

## Production call-path cut

The affected adapter is `crates/rdocx-oxml/src/document.rs:11233`. A repository source inventory of the specific CT_SectPr checked entry finds only one production Rust caller: Native `Document::replace_section_properties_xml` at `crates/rdocx/src/document.rs:41439`. Other explicit calls are lower tests at lower document26753,26927,27114 and the layout test at `crates/rdocx-layout/src/engine.rs:40105`. The lower test module begins at lower document15939 and the layout test module at engine18958, both cfg(test). They are not executed by the harness's ordinary example build. Other checked paragraph/run/table constructors have different bodies and do not make this section adapter reachable merely because they share the method name.

The Native replacement method is an explicit editing API at Native document41434. Source search of its incoming uses finds existing Native unit tests, integration tests, and Python Section.replace_xml at `crates/rdocx-py/src/document.rs:1697` through1708. Native unit calls are in the cfg(test) module beginning at Native document61170. The Python caller is a real affected consumer for final qualification, but it is not called by the Rust sample executable. `crates/rdocx/Cargo.toml:31` through50 contains no rdocx-py dependency. The example does not load Python or invoke the replacement API. No ordinary generator helper calls that Native method.

This incoming-call inventory closes the transitive route question without assuming that an absence of direct example tokens alone proves it. Ordinary generator save/normalization does not secretly invoke this editing operation. `Document::save` at Native document32743 stages output and optionally reopens it before saving. `reopen_prepared_staged` at line33316 routes into package reconstruction at lines33413 through33427. That is normal package/model import, not a call to replace_section_properties_xml or the standalone checked-section constructor. Feature showcase's append at line53944 uses append_document_content and commits its candidate, with no checked-section call. The layout engine's sole checked-section call is in its test module, so deterministic rendering does not add a production inbound path.

Thus none of the49 mapped observations has a positively reachable F400-specific adapter call in this current source. Ordinary CT_Document section parsing and section serialization can still occur, but F400 explicitly leaves those paths unchanged and edits only the standalone checked Start-root adapter. An actual behavior patch that expands beyond that boundary would invalidate this applicability conclusion.

## Bound source identities

| Source | SHA-256 |
|---|---|
| scripts/hash_harness.py | 0d968b4bc9bbe931df6ba3a7a2192d048b5731b8584254206d67a96cf179adac |
| crates/rdocx/examples/generate_all_samples.rs | 4834205c6265b4ed57df698a3d4d2f53b8e7741eff8a6a64518f8a5f36cc15a6 |
| crates/rdocx/src/document.rs | 28670a0f0dacd79292f34ba768c8d786eb1d9243541fc2ae3aeddcf2bd85feb2 |
| crates/rdocx-oxml/src/document.rs | ed62855a39adb96b7dadfc53d9c29bd539de98739fe99719d509dbb3eb27fb0b |
| crates/rdocx-py/src/document.rs | e6ba9c7ac30b7ee5da491443b7045ddc141136ca6451220321abf9d2deeae8b9 |
| crates/rdocx-layout/src/engine.rs | ddb00d85f5e3f9bba4545599ea896e60824bdebcb1211b699e363dc5f6cc8210 |
| crates/rdocx/Cargo.toml | 7ca262e3601754d7422bb89c80301de49f43ae13cf11218382b52fab84895df9 |

## Decision limits

No baseline modification is warranted by this static inventory. This does not pre-accept a future integrated output difference. Reconcile the actual behavior diff, current generator/caller identities and any integration changes before the behavior commit. Final integrated comparison must still check all49 entries under deterministic rendering, and any unexpected delta needs actual source attribution rather than baseline re-recording. Existing historical packages describe recorded inputs, not guaranteed output from a future executable.

Actual OLD/FIXED regression, Native replacement lifecycle, raw/expanded-name/error controls, sensitivity/restoration, HLD, scoped verification and independent implementation microscope remain separate F400 obligations. No F399 completion, provider status or final acceptance is inferred.

END. Review lease released.
