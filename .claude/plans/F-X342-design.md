# F-X342, Write retained run content without redundant namespace declarations

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X320
**Test gate**: regression

Approved revision 3 contract, now implemented in the formal claimed worker on Base `a76009fc92116a84a3e9ad875007984f50716237`. The historical design/prototype sections preserve their original source and qualification boundaries. Current formal evidence and the four actual provider-pin reconciliations are recorded below. This plan stays approved. Independent implementation microscope pass2 reports0defects0smells0nitpicks. Reviewed integration and named final sprint acceptance remain pending. `DESIGN` means `~/rdocx-temp-custody-20261112/s961-f342-design-1`, `R3` its codex-r3 package. Those sources and archived artifacts are historical evidence, not this worker's Cargo target.

Pins: canonical `sprint/s96.1` at 353320b4, which integrates F-X320 (2523a3af, checkpoint 353320b4) and F-X329. The design Base is canonical itself: `rdocx-oxml/src/text.rs` 893dc32e, `rdocx-oxml/src/paragraph_properties.rs` 9691f6d3, `rdocx/src/document.rs` 070bdd12 (sha256 prefixes, `DESIGN/logs/pins.txt`). Every line cited below is a line of this Base unless it names the prototype. The preserved revision 2 prototype changes `text.rs` (314ef2ba) and `paragraph_properties.rs` (2f9c8f81), diff `DESIGN/proto/f342-proto.diff` (803c3048, 82 added and 3 removed lines), with copies `text.f342.rs` and `paragraph_properties.f342.rs`. Revision 3 uses clean product `text.rs` 2ca14aeb and `paragraph_properties.rs` 64f21c68, with exact test-carrier identities and revised-source results below. The original probe, mutant and partial whole runs used the revision 2 files before `rustfmt` rewrapped three expressions (`text.f342.prefmt.rs` a2205f8b, `paragraph_properties.f342.prefmt.rs` 3972c491, `f342-proto.prefmt.diff` 66d29e3e). The difference is line breaks and one trailing comma (`DESIGN/logs/fmt-only.diff`). The original custody runs used `git archive 353320b4` exports under `/private/tmp/s961-f342-*`, each with its own `CARGO_TARGET_DIR`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608` and the pinned oracle bin first on `PATH`, removed with `rm -r` afterwards (`DESIGN/logs/cleanup.txt`).

## Problem

After any model edit, the WordprocessingML writer re-serializes a part from its model. Two kinds of retained content carry a namespace closure from parsing, and the writer emits that closure even where the scope it writes into already holds the binding:

1. **Retained run content.** A run that holds content the model keeps as raw XML (a `w:pict`, a `w:object`, a VML group, a legacy control, a foreign or `w14:` child, an `mc:AlternateContent` choice) records the bindings that content uses in a run root-attribute record when it is parsed. `run_xml_root_in` (`text.rs:11151`) turns each recorded binding into a declaration on the `w:r` start tag. It skips `w`, and `r`, `mc` and `wp` when the part root guarantees them (`ROOT_BINDINGS`, `:11271-11287`), but it declares every other binding, `v`, `o`, `w10`, `w14`, a foreign prefix or `ns0`, though the part root the writer has already emitted binds it to the same namespace. F-X320's story editor strips such a declaration when it places a run (`document.rs`, the run strip), so a paragraph holding such a run saves different bytes depending on whether a story edit or a model edit came last. F-X320 pinned that in its A10 pict legs (`fx320_story_editor_writes_only_needed_namespace_declarations`, `document.rs:59117`, pins `:59855-59870`: 639 2476c58d against 599 d57e5544, and 678 b7a2c6be against 638 18b6617b), and its A20 text box legs pin the same declarations on a retained `w:pict` run (item-xmlns 2, `:59927` on). It recorded the exception in HLD 04 (lines 431 to 442) and in its plan's pass 2 clarification.
2. **Retained paragraph property children.** A `w:tabs` or other retained `w:pPr` child is captured with its closure, `raw_with_external_bindings` (`paragraph_properties.rs:873-877`), and `write_ppr_raw_before` (`:2340`) writes those bytes verbatim, so a Publication `w:pPr` holds `<w:tabs xmlns:w=...>` under a scope that binds `w`. That is the F-X334 pass 2 finding: after `rebuild_toc`, a later `add_paragraph` redeclares `xmlns:w` on the TOC entries' `w:tabs`. The same happens to a document authored with `add_tab_stop`, saved and edited again, which is how the hash harness's `feature_showcase` sample holds four (Hash harness).

The writer already tracks what it emitted. `root_binding_scope`, `emitted_binding_scope`, `emitted_root_binding_scope` and `emitted_ancestor_scope` (`text.rs:402-500`) push a frame for each start tag the writer writes (the part root, a paragraph, a numbering or content control owner), and `emitted_bindings()` (`:504`) reads the bindings in force. Field roots and content-control children already plan their declarations against it (`published_field_root_plan` `:30319`, `content_control.rs:937`). The run root and the paragraph property children do not.

Observed on the Base by `DESIGN/probes/fx342_probe.rs`, run as an example of the Base export (`DESIGN/logs/base-probe.log`). Every leg saves, reopens and scans every XML part of the package for redundant declarations (a declaration below the root whose prefix and namespace equal the binding the element already inherits), for unresolved prefixes and for foreign names (a `w`, `r`, `mc`, `v`, `o`, `w10`, `w14` or `x` name that resolves to a namespace other than its own). The O legs run a story edit and `add_paragraph` in both orders and compare every saved part.

| Leg | Route | Base |
|---|---|---|
| M-S1 to M-S11 | each retained shape in a run under a root that binds every prefix it uses, then `add_paragraph`: S1 `w:pict` with `v:shape`, S2 `v:rect o:spid`, S3 `v:group`, S4 `w:object` with `o:OLEObject`, S5 `w:object` with `w:control r:id`, S6 a foreign `x:mark` child, S7 a `w14:foo` child, S8 `w10:wrap`, S9 `v:imagedata r:id`, S10 `mc:Ignorable` on `v:shape`, S11 a run `mc:AlternateContent` with `Requires="wps"` | 1 to 2 redundant each on the `w:r` (`xmlns:v`, and `xmlns:o`, `xmlns:w10`, `xmlns:w14` or `xmlns:x` where used). `r`, `mc` and `wp` are never redeclared, and `wps`, used only as a token, is not declared |
| N-S1 to N-S11 | the same shapes in an `ns0` main part | 1 to 3 redundant each, `xmlns:ns0` on every retained run besides the shape's |
| V1 | S1 with the producer's own `xmlns:v` on the run, root binds `v` | 1, the same bytes as M-S1 |
| V5 | F-X320's A10 fixture, a root binding only `w`, `r` and `v` | 612 a4224eaf, 1 |
| O, 13 cases by 2 routes | A10, S1 to S11 and V1, each with `edit_story_paragraph` or `add_story_bookmark` before and after `add_paragraph` | 26 of 26 differ by order, in `document.xml` only, for example A10 639 2476c58d against 599 d57e5544 |
| C1 | the S1 run in a comment, then `add_comment` | `comments.xml` 1021 2c73e80f, 1 |
| Q1, Q2 | a retained `w:tabs` that declares `w` itself, `w` and `ns0` roots, then `add_paragraph` | 941 8f9f9e89 and 1014 ffd3ba97, 1 each |
| Q3, H1 | Q2 after a story edit, and the same property child in an `ns0` header after a header story edit | 1004 bb16ef65 and `header1.xml` 594 e48fbdcc, 1 each |
| G1 | Q2's property child in a paragraph that binds `w` elsewhere | 986 e086c471, 1 |
| T2-w | `rebuild_toc`, then `add_paragraph` | 2013 648364a7, 6: two `w:tabs xmlns:w` and four bookmark markers (the markers are `rebuild_toc`'s own, F-X334) |
| T2-ns0 | the same in an `ns0` part, where the Base refuses the TOC rebuild (F-X334) | 1264 de944bbb, 4 `w:r xmlns:ns0` on the TOC field's retained runs |
| controls | P-S1 to P-S11 (open and save), M-C1 a plain run, M-C2 the pict run in a run-level `w:sdt`, V2 a root that lacks `v`, V3 a root that binds `v` elsewhere, H2 a header pict after a story edit, T1 `rebuild_toc` alone, F1 a footnote pict after `add_footnote` | equal on both trees |
| V4, V6 to V9 | a paragraph that declares a binding itself, alone or rebinding a prefix that a run or property child binds back | 1 or 2 each. The main part restores these paragraph declarations after the writer (Approach, limits) |

No part of any package holds an unresolved name on the Base. The only foreign names are V8's and V9's `v:other` and `x:other`, which the fixtures bind to `urn:fx342:other` on purpose, on both trees.

**Behaviour search.** The two writers above are the only places a Publication writer copies a parse-time closure onto a retained element without consulting the emitted scope. `raw_with_external_bindings` (`text.rs:30664`) and its `_in` and `_and_map` forms are called 156 times in `rdocx-oxml` to close retained content at parse time (`DESIGN/logs/inventory.txt`, which also lists every `emitted_bindings()` reader). Their Publication writers either plan against `emitted_bindings()` (field roots, content-control children, revision raw, `bindings_for`), write the closure on a part root, or are covered by these two: run root-attribute records and `w:pPr` raw children. The every-part scan agrees: across the 120 legs' saved parts on the Base, every redundant declaration below a root is on a `w:r`, on a `w:pPr` child, or is outside this story (F-X334's TOC bookmark markers in T1 and T2, and the generated `w:footnote` in F1, Findings outside scope).

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, the generic story content mutation paragraph, lines 420 to 450, with F-X320's retained-run exception at lines 431 to 442.
- `.claude/plans/F-X320-design.md`, "INT clarification, microscope pass 2 scope", item S1 (line 403).
- `~/rdocx-temp-custody-20261112/s961-f320-impl-1/reviews/F-X320-microscope-pass-2.md`, S1 and the outside finding, and `F-X320-microscope-pass-3.md`, the pict fixtures and the first nitpick.
- `docs/hld/14-development-backlog.md`, F-X342, line 9670.

## Approach

One file pair changes, `crates/rdocx-oxml/src/text.rs` and `crates/rdocx-oxml/src/paragraph_properties.rs`. One rule: **a Publication writer declares on retained content only the bindings the scope it has emitted does not already hold with the same namespace.**

### 1. The run root

`run_xml_root_in` (`text.rs:11151`) reads the emitted scope once, for the Publication role only, and counts a recorded binding as held when that scope binds the same prefix to the same namespace:

```rust
let emitted = emitted_bindings();
let held = if role == XmlWriteRole::Publication { emitted.bindings() } else { Vec::new() };
// in the loop over recorded bindings, beside the r, mc and wp guarantees
let held = held
    .iter()
    .any(|(bound, namespace)| *bound == prefix.as_str() && *namespace == value.as_str());
if guaranteed || held {
    continue;
}
```

The Source role keeps today's behaviour, because a Source fragment is placed later by F-X320's story editor, which strips against the destination. `emitted_bindings().bindings()` resolves inner frames before outer ones, so a paragraph or content control that rebinds a prefix is seen before the part root. A binding the run declares itself counts as held too when the emitted scope holds it. That is safe in the main part, where `MainPartBlocks` restores a modeled owner's own source declarations after the writer (V6, V8), and in parts without that restoration the emitted scope is the whole scope.

### 2. Paragraph property children

One helper beside `raw_namespace_declarations`:

```rust
/// `raw` without an `xmlns:w` of WordprocessingML on its root start tag, when
/// the writer emits it under a Publication `w:` parent. That parent's own
/// name already binds `w` there, so the retained child's parse-time closure
/// repeats it. Any other declaration may be the child's own, under a parent
/// whose source declarations are restored after the writer, so it stays.
pub(crate) fn without_publication_word_declaration(raw: &[u8]) -> Result<Cow<'_, [u8]>>
```

(prototype `text.rs:30773`). It returns the bytes unchanged unless an emitted frame exists and binds `w` to WordprocessingML (`has_foreign_word_binding` false), the root element's name starts with `w:`, and its start tag declares `xmlns:w` with that namespace. `write_ppr_raw_before` (`paragraph_properties.rs:2340`) passes all four retained-child writes through it: the merged border carrier, merged selected tabs, unselected retained tabs, and other retained children. The border route is included after `CT_PBdr::merge_source_in`, before transport accounting. The namespace removal is surgical: it uses the validated target attribute and its lexical value bounds to remove the attribute key, equals sign, value delimiters and one immediately preceding whitespace separator. Every other byte, including extra spacing, quote spelling, escaped values, unrelated producer attributes, descendants and all bytes outside the root start tag, is preserved. It never rebuilds the start tag or normalizes retained attributes. Parser and bounds errors remain errors, without publishing a partial result. The rule is limited to `w` on purpose. The main part restores a paragraph's own source declarations after the writer (`MainPartBlocks::serialize_in`, `rdocx/src/document.rs:11584`, over `body_item_xml`), so the writer cannot see a paragraph that rebinds another prefix. A retained child that binds that prefix back to the root's namespace would then land in the paragraph's namespace if its declaration were dropped (V9, mutant K3). The `w:pPr` start tag itself is written as `w:pPr` and relies on `w` meaning WordprocessingML, so a child's `xmlns:w` of WordprocessingML is redundant wherever that start tag is valid.

### Limits

- A paragraph's own declarations reach the main part only through the post-writer restoration. Where a paragraph declares a binding the root lacks, a retained run under it still declares it (V4), and a retained child's own declaration that equals the root's is kept (V6 to V9). Both orders still save the same bytes (O-V4), so the HLD 04 equal-bytes promise holds. Making the writer see those declarations is Q-F342-2.
- Historical `rebuild_toc` bookmark markers (T1, T2) belonged to F-X334. The actual claim Base includes that completed provider and the corresponding four current TOC pins are recorded below.

### Semver and outputs

`rdocx-oxml` and `rdocx` (published 0.17.0) gain no public item and change no public signature. Saved bytes change after a model edit of any part that holds retained run content or a retained paragraph property child that repeats a held binding: the main part, comments, headers and footers, footnotes and endnotes, through every Native, Python, CLI and WASM route that saves after a model edit. After the redundant declarations are removed, each part equals the predecessor's (A9). A plain open and save is unchanged (P legs). Patch level. The hash harness changes two XML entries in two samples, declared under Hash harness.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| A retained run declares only what the emitted scope lacks | every model edit followed by a save, in every part with a `w:r` writer (`add_paragraph`, `add_comment`, story edits that re-serialize, Python, CLI, WASM) | `run_xml_root_in`, `emitted_bindings` | each part's bytes, every part scanned, reopen, both edit orders |
| A retained paragraph property child does not repeat WordprocessingML `w` | the same, for paragraphs with retained `w:pPr` children, `add_tab_stop` output reopened and edited included | `write_ppr_raw_before`, `without_publication_word_declaration` | the same, and the hash harness sample |
| Unchanged | plain open and save, Source fragments (F-X320's story editor strips them), parse | no Publication write, or the Source role | P legs, Q3, H1, whole binaries |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Publication `w:r` with retained content | Declares a recorded binding only when the emitted scope does not bind its prefix to the same namespace. `w` stays undeclared, `r`, `mc` and `wp` keep their guarantees, a token-only prefix is still not declared | `text.rs:11151-11306` | A1 to A4, C1, K1 |
| Publication `w:pPr` retained child | Drops only its own `xmlns:w` of WordprocessingML, under an emitted frame that binds `w` there | prototype `text.rs:30773`, `paragraph_properties.rs:2340` | A5, A6, C2, C3, K2, K3 |
| Both edit orders | A story edit and a model edit save the same bytes in either order | F-X320's run strip and this rule | A3, O legs |
| Namespace correctness | Every part of every package: names resolve, and none resolves outside its namespace except the fixtures' deliberate `urn:fx342:other` names | `DESIGN/probes/fx342_probe.rs` `unresolved`, `foreign` | A10 |

## Dependency readiness

The backlog declares `**Depends on**: F-X320` (`docs/hld/14-development-backlog.md:9670`). F-X320 is integrated at 2523a3af and checkpointed at 353320b4. This is the design Base. Before claim, re-pin against the actual integrated source and refresh only affected local evidence. A historical design Base does not itself establish future claim readiness. F-X342 changes only `rdocx-oxml`, and reads F-X320's story editor behaviour through public API. It moves 18 legs of one F-X320 test, the 2 A10 pict legs and 16 A20 text box legs (Test plan, re-pins). F-X334 (approved revision 4 provider, actually integrated and present in the claim Base) changes `rdocx/src/field.rs`, `bibliography.rs` and `document.rs`, none of which F-X342 edits. Historical design TOC legs kept marker declarations and the ns0 refusal. The actual claim Base already contains the F334 repair, and only its four changed TOC expectation blocks are reconciled in the formal evidence below. F-X342 can be claimed before or after F-X334. F-X343 depends on F-X334 and touches neither file.

## Acceptance criteria

Fixtures are the probe's, written by the new test with public API only. Producer parts go in through `OpcPackage` (the main part, the comments, footnotes and header parts, and an external relationship `rId99` for the `r:id` shapes), as existing tests do. Each leg reduces to one string: the outcome, then every saved XML part's name, byte length, sha256 prefix, redundant declarations, unresolved names and foreign-name count. One `assert_eq!` compares the vector, and each O case adds its order verdict. Values are from `DESIGN/logs/proto-probe.log`.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | M-S1 to M-S11 | `document.xml` 843 7a9ce6e6, 861 24c34e16, 861 1884b9c1, 878 f3449fe6, 872 41d13d5d, 837 e23ac83b, 826 46555336, 877 341dc45a, 879 028b315f, 862 89b99a1a and 978 88f6efc5, each clean | Retained run shapes | `retained_content_declares_only_namespaces_its_position_lacks` in `crates/rdocx/tests/regression_test.rs`, after `field_results_declare_only_namespaces_their_position_lacks` or, before F-X334 lands, after `generated_table_authoring_smoke_test` | none |
| A2 | N-S1 to N-S11 | 920 f6231fdd, 938 6cd7f337, 938 01e53175, 955 a8a7afae, 951 f52bd3dd, 910 0f8a5e6e, 899 89e43192, 954 fbfa7140, 956 2b90d51e, 939 f625578d and 1059 ddaf2dba, each clean, no `xmlns:ns0` on a run | `ns0` main part | Same test | none |
| A3 | The 13 O cases by 2 routes | Every pair equal. The A10 fixture saves 599 d57e5544 after `edit_story_paragraph` and 638 18b6617b after `add_story_bookmark` in both orders, the bytes F-X320 pinned for the later order | Edit order | Same test | none |
| A4 | V1, V5 and C1 | V1 843 7a9ce6e6, as M-S1. V5 572 1042ccba. C1 `comments.xml` 981 c931a23f, each clean | Producer run declaration, A10 fixture, comments part | Same test | none |
| A5 | Q1, Q2, Q3, H1 and G1 | 870 c6d4d68e, 943 1460c8dc, 933 34400767, `header1.xml` 523 9335cdc1 and 915 86db8f15, each clean. O-Q1 and O-Q2 equal in both orders | Retained paragraph property child | Same test | none |
| A6 | T2-w and T2-ns0 on the actual claim providers | T2-w 1587 83dd7586 and T2-ns0 1676 418e379a, clean. F334 already removes the old marker declarations and ns0 refusal. F342 removes only the retained redundant run/tabs declarations demonstrated below | Rebuilt TOC then a model edit | Same test | none |
| A7 | Controls: P-S1 to P-S11, M-C1, M-C2, V2, V3, H2, T1, T-ns0, F1 | Byte-equal on both trees | Unchanged routes | Same test | none |
| A8 | V4 and V6 to V9 | V4 612 5c16a8e5 and V6 883 6aecf017 and V8 945 e2205a3b equal on both trees. V7 907 b368832f and V9 969 9a64d671 lose only their `w:tabs xmlns:w`. Each keeps one declaration that a restored paragraph declaration makes necessary or repeats, and every name keeps its namespace | Restored paragraph declarations | Same test | Q-F342-2 |
| A9 | Every saved XML part of every leg, 1205 parts | After removing redundant declarations from both trees, all 1205 are byte-equal | Only declarations change | `DESIGN/probes/strip_compare.py`, `DESIGN/logs/strip-compare.log` | none |
| A10 | Every saved part of A1 to A8 | Nothing unresolved. No foreign name except V8's and V9's deliberate `urn:fx342:other` names, one each on both trees | Namespace correctness | Same test | none |
| A11 | Existing controls | Whole `rdocx-oxml` lib, rdocx lib, `integration_test` and `regression_test` outcomes equal to the Base apart from the re-pins | Every other consumer | Test plan | Final gate |

Semantic predecessor RED: A1, A2, A3 (26 order pairs differ), A4, A5, A6 and A8's V7 and V9 (redundant declarations). A7 and A11 are controls equal on both trees. The new test uses only public API present at 353320b4, so it compiles on the Base.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Retained run content under a scope that binds its prefixes, `w` and `ns0` parts, main and comments parts | No declaration on the run | The emitted scope ignored (K1: the 11 M legs, the 11 N legs, V1, V5, C1, T2-ns0 and the 26 first-order O legs, each order pair differing again) |
| C2 | Retained paragraph property child that repeats WordprocessingML `w` | Bare child | The child written verbatim (K2: Q1, Q2, Q3, H1, G1, T2-w, V7, V9 and the eight O-Q legs) |
| C3 | A property child whose own declaration differs from a restored paragraph declaration | The child's declaration kept | Every emitted-scope binding stripped from the child, the rejected first prototype (K3: V7, and V9, where `x:mark` lands in the paragraph's `urn:fx342:other`) |
| C4 | Controls: plain open and save, plain runs, a pict in a run-level `w:sdt`, roots that lack or rebind `v`, a header pict after a story edit, a footnote | Equal on both trees | Any rewrite of a part that needed none |
| C5 | A Publication guard on the property helper | Unchanged where no Publication frame binds `w` to WordprocessingML | The guard dropped: K4 moves no public corpus leg, but both revised direct guard/Source tests fail, Q-F342-3 |

Omitted axes. Headers and footers reach the same run writer through `header_footer.rs`'s emitted root scope, and no public model edit re-serializes an existing header with a retained run, so the header legs are story edits (H1, H2). Endnotes share the footnotes writer. A footnote model edit writes the new footnote and leaves the existing ones' bytes (F1). Textbox content inside a `w:pict` is part of the run's raw content and moves with it.

## Rejected alternatives

- Strip every declaration the emitted scope holds from retained paragraph property children, the first prototype. The writer cannot see a paragraph's own declarations, which the main part restores afterwards, so a child that binds a prefix back to the root's namespace lands in the paragraph's (V9, K3).
- Keep a run's own declaration out of the held test. The main part restores a modeled owner's own declarations after the writer, so the exclusion changed no leg (the first mutant run's K2 left all 117 legs equal, `DESIGN/logs/mutants-try1/`), and in parts without that restoration the emitted scope is the whole scope.
- Close retained content without the part root's bindings at parse time. A retained element must stay self-contained, because copies, moves and imports place it elsewhere.
- Strip in a post-pass over the saved part. It would have to re-derive every scope the writer already tracks, and would also rewrite producer bytes F-X334 and F-X340 keep.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `retained_content_declares_only_namespaces_its_position_lacks` in `crates/rdocx/tests/regression_test.rs`, porting the probe's legs with its every-part scans as private test helpers | A1 to A10 |
| local scoped | regression | Predecessor: claim Base with the new test only, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test regression_test retained_content_declares -- --nocapture` | RED as stated, observed by the probe on this Base (`DESIGN/logs/base-probe.log`) |
| local scoped | regression | Fixed source, same command | GREEN, observed by the probe (`DESIGN/logs/proto-probe.log`, `legdiff-base-proto.log`: 68 of 120 legs move, every order pair equal) |
| local scoped | regression | Strip comparison over the two dump sets | A9 |
| Historical original prototype | regression | Mutants K1 to K4 as `DESIGN/proto/mutants342/apply_mutant.py` applies them, run by `run_mutants.sh` in one export on a fresh copy of the prototype sources each time, sha256 per mutant (`DESIGN/logs/mutants/mutant-shas.txt`) and a verified restore (`chain.log`, "restored a2205f8b 3972c491") | K1 to K3 are RED exactly on the legs C1 to C3 name, observed against `DESIGN/logs/proto-probe.log` with `legdiff.py` (`DESIGN/logs/mutants/K*.legdiff`), every set distinct. K4 moves no leg (Q-F342-3) |
| local scoped | regression | Re-pins | One F-X320 lib test, `fx320_story_editor_writes_only_needed_namespace_declarations`, changed as `DESIGN/proto/apply_repins.py` (851b4e8f, with `a20-repins.json` 9364a20d) applies it, giving `document.rs` d5a4e632 on the Base. Its single vector moves in 18 legs. The A10 pict "then add_paragraph" legs become the "after" legs' values, 639 2476c58d item-xmlns 1 to 599 d57e5544 item-xmlns 0 and 678 b7a2c6be item-xmlns 1 to 638 18b6617b item-xmlns 0, with the comment saying both orders now agree. 16 A20 legs, whose fixture holds a `w:pict` text box with `x:box` under a root binding `v` and `x`, lose the run's `xmlns:v` and `xmlns:x` (59 bytes, item-xmlns 2 to 0) and their package hashes move, for example `A20 tracked body then box` 2946 0029104a to 2887 ad201517, package a00ea62e to f6eea485. The four `single ... picture` legs and every other leg keep their values. Predecessor with the re-pins: the test fails in exactly those 18 legs and the other two `fx320_` tests pass (`DESIGN/logs/s961-f342-repin-brp.log`). Prototype with the re-pins: all three pass (`s961-f342-repin-m1.log`). Before the A20 re-pins were found, an A10-only re-pin failed on both trees (`*-a10only.log`), which is how the 16 A20 legs were identified |
| local scoped | regression | Whole `rdocx-oxml` lib, rdocx lib, `integration_test` and `regression_test`, Base and prototype | Partly observed (`DESIGN/logs/whole-base/`, `whole-proto/`): `rdocx-oxml` lib 1319 passed on both trees, outcomes equal. Whole `integration_test`: equal, 591 passed, 8 ignored and the same two export failures on both trees. Those original rdocx lib and `regression_test` runs were stopped unfinished. The Codex continuation runs the formatted prototype and the Base with all 18 re-pins in both exports, using exclusive targets and semantic TEST/DEV opt-level 1 from the initial launch. Whole rdocx lib: Base exits 101 with 1217 passed, 1 expected failure and 13 ignored, prototype exits 0 with 1218 passed and 13 ignored. Exact comparison finds one changed outcome, the re-pinned F-X320 test, and its assertion vector differs in exactly 2 A10 and 16 A20 rows out of 61. Every other lib outcome and ignore reason is equal. The new whole `regression_test` pair exits 0 on both trees: 2533 passed, 7 ignored, zero failed, with all 2540 named outcomes and ignore reasons equal. Exact inputs, commands, logs, artifact fingerprints and the lib/regression comparisons are retained in `DESIGN/codex-r2/` |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx-oxml -p rdocx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Observed in a restored mutant export with the probe example removed (`DESIGN/logs/proto-fmt-clippy.log`): clippy passes. `cargo fmt --all --check` reported the three rewrapped expressions the prototype now carries formatted (`fmt-only.diff`), and nothing else |
| final sprint | risk rider | `/verify --full` with the hash harness, the Python suite and the CLI tests | Final acceptance pending. Keep the 49-entry baseline unchanged. The revised checker exits 1 on the two declared `feature_showcase` and `report` XML deltas, with the other 47 entries matching. Reviewed expected-delta accounting must remain distinct from an unchanged or literal green harness claim |

Revision 3 extends the same A5/A9 asserting regression with legal producer-attribute cases: both quote delimiters, literal opposite quotes, escaped values, unrelated root spacing and attributes, and retained descendants. Pin exact output as the input with only the targeted namespace span and its immediate separator removed. Run the same public oxml and Native edit/save/reopen inputs against the old bad prototype and repaired source. The border fixtures cover retained and edited selected borders, admitted duplicate carriers, ordinary and scoped edits, both edit orders and required foreign rebinding. Preserve both duplicate producer carriers and unknown payload, not just a valid reopen. Add the direct no-frame/foreign-frame and Source-preservation assertions to the existing `text.rs` test module, with no new shipping module or binary. The existing Native regression entrypoint remains the public consumer test home. B1 bypasses only the border helper call so the new border fixtures must reject the exact missing route even though the old 120-leg corpus does not.

Test gate: regression. No external oracle is promised.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the generic story content mutation paragraph: remove "The exception is a run holding retained content, such as a `w:pict` or `w:object` run, a VML group, a legacy control or a foreign child. On a model save the writer declares on that run each binding its content uses in an element or attribute name, other than its root bindings `w`, `r`, `mc` and `wp`, even when the part root already holds it. A binding used only as an `mc` token, such as `wps` in `Requires`, is not declared. The story editor declares none of them, so a paragraph holding such a run saves bytes that depend on whether a story edit or a model edit came last. F-X342 removes this exception." and ", apart from the retained-run exception", and add after "already supply it." the sentence "The model writer follows the same rule for a run holding retained content, such as a `w:pict` or `w:object` run, a VML group, a legacy control or a foreign child, and for a retained paragraph property child's WordprocessingML binding, so a story edit and a model edit save the same bytes in either order."
- `.claude/plans/F-X320-design.md`: append to the pass 2 clarification's S1 item "Removed by F-X342: both orders now save the later order's bytes, the A10 pict legs pin them equal, and 16 A20 legs lose the retained run's `xmlns:v` and `xmlns:x`." The plan is otherwise historical.
- `docs/hld/14-development-backlog.md`: none at approval.

## Risk routing

- **Serializer output change in a published crate**: every part that holds retained run content or a retained paragraph property child, after any model edit. Exact bytes per leg, the every-part scan, the strip comparison (A9), the whole binaries (A11), the declared harness change. Final `/verify --full`.
- **XML placement and namespace correctness**: the emitted-scope test, same-namespace matching, the restored paragraph declarations (V4, V6 to V9), foreign-name scan, mutants K1 and K3.
- **Shared semantic behavior with multiple consumers**: one run writer and one property writer behind every part writer that re-serializes, the main part, comments and headers sampled.
- Not triggered: no unit, layout rule, crate edge, trait, generic, module, file, flag or public signature.

## Hash harness

Revision 3 changes exactly two XML entries. The original checker's code and baseline stay unchanged. A recorded local adapter adds only the required explicit manifest and `--locked --offline --jobs 2` to its internal sample-generator Cargo command, using the same prototype tree and target. Pinned Python 3.12 runs the checker. Its actual exit is 1 (`R3/HASH-CHECK-RESULT.json`), never a literal unchanged or successful check claim.

`R3/HASH-DELTAS-R3.json` authenticates complete outputs against a freshly generated Base. The unchanged sample generator links the already authenticated Base libraries read-only, with only its compile-time output directory moved to private scratch. The Base tree and target remain untouched. All 49 resulting Base entries match the baseline. Revised output matches the other 47 entries, including every PNG and PDF entry.

- `feature_showcase:word/document.xml`: 33157 to 32660 bytes, `ad275d2e793fadbea37ca8c4a8d02890cae85caa0ff4326432e61f582ec148d0` to `30476261371921b0b3e3320d1151f3d4aef1f84384c138fd7f2e2ed5b65d8466`. Exactly four Word declarations on `w:tabs` and three on `w:pBdr` disappear, with no other byte change.
- `report:word/document.xml`: 14308 to 14237 bytes, `33c069df26f72df9963e86ff8e050a57bd25c38ae05061098020a210d1c32824` to `3400b81b157e71a86d72bc1d4ff8d7d3d60efcc92c23d09a0ad65c8d342b0760`. Exactly one Word declaration on `w:pBdr` disappears, with no other byte change.

The preserved revision 2 result changed only the four tabs declarations, to `6195cb0d`, and missed the adopted border carrier. D2 repair therefore invalidates its four-tabs-only output contract. The additional four border declarations are inside the adopted all-retained-child scope, but this expanded exact declaration must receive independent review. No prior expected-delta approval automatically covers it.

The user prohibits baseline re-recording. Keep all 49 entries at SHA-256 `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`, state both deltas in the labelled behavior commit, and retain the actual checker exit separately from reviewed expected-delta accounting. Every additional or unexplained delta blocks. Final integrated full-gate qualification remains pending.

## Implementation checklist

- [x] Actual claim Base, F320 ancestry and exact original lower-source re-pin.
- [x] Genuine original-product semantic RED with asserting public cases and exact18 F320 expectations, exclusive own target.
- [x] Approved run-root held bindings and surgical helper on all four retained pPr paths.
- [x] Public and direct GREEN, actual K1 to K4 plus B1, complete source/artifact/log identities and exact358 restoration with rebuilt GREEN.
- [x] Exactly2 A10 and16 A20 re-pins with semantic Base RED, fixed all3 tests GREEN and no other NativeDoc changes.
- [ ] Final A11 whole-library/integration/regression union. Historical paired runs remain attributed, no new per-worker whole campaign.
- [ ] Authenticate and independently review both exact `feature_showcase` and `report` XML deltas, preserve all 49 baseline entries unchanged, and retain the literal check outcome separately from final expected-delta accounting
- [x] Approved HLD04 writer-rule paragraph and exact historical F320 S1 annotation.
- [x] Independent `/microscope` review, pass2 reports0defects0smells0nitpicks
- [x] Labelled behaviour commit `F-X342, write retained run content without redundant namespace declarations`, with `Tests,` and `Harness, expected feature_showcase and report document.xml deltas, four tabs and four border declarations removed, baseline unchanged` trailer lines

## Contract closure

Every promised operation has an entry point and an A-ID: retained run shapes (A1), the `ns0` part (A2), both edit orders (A3), the producer declaration, A10 fixture and comments part (A4), retained property children (A5), the rebuilt TOC (A6), controls (A7), restored paragraph declarations (A8), only declarations change (A9), namespace correctness (A10), unchanged consumers (A11). Each mechanism has a discriminating negative control. The four main mutants have actual revised-source results, and the additional precise border bypass independently fails the new border cases. K4 remains observationally unchanged on the original public corpus but fails the two direct guard/Source tests (Q-F342-3). One rule owner: the emitted scope, `emitted_bindings`, read by both writers. No public operation is added. No cached projection, numeric rule or performance budget is involved: the added cost is one scope read per retained run and one start tag read per retained property child. The plan stays a draft until an independent contract pass finds it closed and the INT approves it.

## Findings outside scope

- **F-X354, generated note declarations.** `serialized_note_fragment` closes the generated owner against the serialized source root (`rdocx/src/document.rs:18241-18242`), then `flush_dirty_related_story_models_in` appends it beneath the actual existing note root (`:32679`, `:32701-32705`). F1 on both trees succeeds and reopens, but `/word/footnotes.xml` 1214 `eedf41d4` contains two redundant declarations, `w:footnote xmlns:r` and `xmlns:w` (`DESIGN/logs/proto-probe.log:1333-1341`). The exact producer fixture is `DESIGN/probes/fx342_probe.rs:585-595`. No existing story owns generated note wrappers. Recommend a bounded S successor after F-X342 covering the shared footnote/endnote helper, actual destination scope, ordinary and scoped additive publication, preservation of producer note XML and necessary rebinding, with no new public API. The INT registered F-X354 under Q-S961-INT-66 after F-X342 in commit `1e0fedae`, adopting this recommendation. Registration does not establish design approval or implementation. This is not a scope waiver.
- **F-X355, final modeled-owner namespace scopes.** `MainPartBlocks::serialize_in` writes body items (`rdocx/src/document.rs:11696`) before `replay_nested_namespace_declarations_in` restores source-owner declarations (`:32992-32997`, helper `:4823`). V4 retains a redundant run `xmlns:v` under the paragraph's `xmlns:v`, while V6 and V7 to V9 retain source-replay duplicates as the final owner scopes change (`DESIGN/logs/proto-probe.log:298-352`, fixtures `DESIGN/probes/fx342_probe.rs:418-454`). V8/V9 deliberately retain other-namespace names, so indiscriminate removal would corrupt QName meaning. No existing story owns that final scope/replay agreement. Recommend a bounded M successor after F-X342, with exact scoped publication and producer-preservation rules, absent/same/different bindings, both edit orders and reopen. The INT registered F-X355 under Q-S961-INT-67 after F-X342 in commit `1e0fedae`, adopting this recommendation. Registration does not establish design approval or implementation. F-X342 remains limited to its currently emitted scope (Q-F342-2).

## Open questions

Each recommendation below is explicit for INT adoption under the user's standing instruction to take the recommendation without another question. The designer does not approve its own contract. Consequences remain part of acceptance, including the single intentional harness mismatch and separately owned residuals.

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F342-1 | F-X342 Approach 2, A5, A6, Hash harness | Recommendation A: cover all retained property children's WordprocessingML binding at the same four retained-child writes, rather than only `w:tabs`. Acceptance consequence: every saved supported retained child keeps QName meaning while redundant Word declarations disappear. The four tabs and four border declarations produce the exact two-entry XML deltas stated above. The border additions are the D2 correction inside this adopted scope and require fresh independent expected-delta review. Baseline re-recording is forbidden, so the literal check remains an explained mismatch until final reviewed accounting, never an unchanged claim | Recommended A for INT adoption by the standing ruling. No baseline write or final pass is authorized |
| Q-F342-2 | F-X342 Limits, A8, Findings outside scope | Recommendation B: retain V4 and V6 to V9 as explicit residuals here, and route the final modeled-owner scope and namespace replay contract to its own S96.1 story. Acceptance consequence: F-X342 preserves the currently required child/run bindings and both edit orders stay equal. It does not claim that the post-writer replay residuals are removed, and no blind stripping is permitted. The separate story must preserve rebinding and producer-scope meaning | Recommended B. The INT registered F-X355 under Q-S961-INT-67 after F-X342 in `1e0fedae`. No F-X342 scope expansion |
| Q-F342-3 | F-X342 Approach 2, C5, K4 | Recommendation A: keep the Publication/Word-scope guard as the helper's defensive precondition. Acceptance consequence: Source fragments and foreign-Word frames keep their closures. K4 changes no leg in the original bounded public corpus. In revision 3 both direct guard/Source tests actually fail under K4 and pass after exact restore, so that narrower direct layer now independently discriminates the precondition. The public-corpus limitation is retained. K1 to K3 keep their actual 52, 16 and 2 changed public legs. Keeping the guard is the adopted decision, now with direct negative-control evidence | Recommended A for INT adoption by the standing ruling, with the K4 evidence limitation retained |
| Q-F342-4 | F-X342 size | Recommendation S: retain the two existing serializer owners, four bounded mutants plus one precise border-bypass control, two XML hash entries and the 18 expectation re-pins as one labelled behavior change. Acceptance consequence: no new abstraction, public API or unrelated namespace cleanup enters this story, and the two outside findings keep separate homes | Recommended S for INT adoption by the standing ruling |
| Q-F342-5 | F-X342 Test plan | Recommendation B: consume scoped Native serializer evidence locally and run the Python suite once in the final integrated union. Existing Python byte assertions near `test_core.py:2665-2700` concern `v:` and `q:` property children, which this rule preserves. Acceptance consequence: shared bindings receive no local Python pass claim, and actual installed Python, CLI and WASM/final union qualification remains due without repeating unaffected broad suites per worker | Recommended B for INT adoption by the standing ruling |

## Historical revision 2 continuation provenance

The Codex designer resumed the stopped draft on 2026-11-14, preserving revision 1 and its original evidence. This is design work, not a contract review, self approval, implementation claim or final qualification.

The new paired runs use fresh `git archive 353320b4` exports under `/private/tmp/s961-f342-codex-design/base` and `proto`, with separate `base-target` and `proto-target`. Before Cargo, each driver asserts its absolute working directory, resolves its explicit manifest with `cargo locate-project`, and authenticates the Cargo metadata workspace and target directories. Both trees receive the same 18 expectation re-pins, producing Native `document.rs` SHA-256 `d5a4e632e4826a7c85a743afcdfefc15901b87b73b2f18232bda50acba7fe388`. Each closure has 358 authenticated inputs. Only the intended `text.rs` and `paragraph_properties.rs` differ across the exports (`codex-r2/INPUT-COMPARISON.json` and both source manifests).

The driver selects toolchain 1.97.1 ahead of the pinned oracle bin, `RUST_MIN_STACK=8388608`, `--locked --offline --jobs 2`, and TEST/DEV opt-level 1 from its initial launch. This is semantic evidence only, with no performance inference or default-profile equivalence claim. No earlier default-profile attempt was launched in this continuation. No source, manifest, test profile or target association changed while the binaries ran. `PREFLIGHT.json` and each result receipt retain actual commands, working directories, source guards, child exits, log hashes, artifact hashes and Cargo fingerprints.

The formatted prototype is authenticated against the original preformatted sources: `rustfmt --edition 2024 --emit stdout` of each original source equals the retained formatted source byte for byte (`codex-r2/FORMATTING-IDENTITY.json`). This supports reuse of the original scoped probe, mutant, oxml lib and integration observations with their original provenance and limitations. It does not relabel an interrupted run as completed or the two common integration export failures as passes.

The new whole lib comparison has 1231 named outcomes per tree. Base exits 101 with 1217 passes, 1 expected failure and 13 ignored. Prototype exits 0 with 1218 passes and 13 ignored. The only outcome difference is `document::tests::fx320_story_editor_writes_only_needed_namespace_declarations`. Its Base assertion holds 61 rows, with exactly 2 A10 and 16 A20 rows differing from the new expectation. Every other outcome and ignore reason is equal (`codex-r2/LIB-COMPARISON.json`). The Base test binary is `73e041d9c31bf45bce254150378315127bad7d26f29d2735c488510afa9aa8c7`, the prototype is `e6b52ef146258503abbe2bbb519a4399c5ae240ac56a68943f471715bce90a6d`. Their selected TEST profile is `6149052263147086101`, with identical features and rustflags.

Independent authentication of the retained harness part finds exactly four Word namespace declarations removed from `w:tabs`, with complete hashes stated above, 33157 to 32873 bytes, and the unchanged 49-entry baseline identity. `codex-r2/HASH-DELTA-IDENTITY.json` records that proof and the actual custody literal check exit 1. This continuation does not run a new final harness or any Python, CLI, WASM, full verification, NativeAll, PythonAll, timing or RSS gate. Those remain integrated acceptance work.

The new complete `regression_test` runs both exit 0 with 2533 passed, 7 ignored and zero failures. All 2540 named outcomes, including every ignore reason, are identical (`codex-r2/REGRESSION-COMPARISON.json`). The Base binary is `9132111c35f0fc655f42b6aa04fdefab38cd8ff614a1d30a85d10fd20705d60d`, the prototype is `b65f240fffd3ac50f57e477528163d58521e38ec5e5d144e6155b7d4163c6862`. Their selected TEST profile is `6149052263147086101`, with matching features and rustflags. Both final source guards pass. The two driver processes actually finish with exit 0 after retaining the expected Base lib failure and continuing to regression. No source or target is changed for a retry.

The INT registered the two confirmed outside findings in `1e0fedae`: F-X354 under Q-S961-INT-66 and F-X355 under Q-S961-INT-67, both after F-X342. The five recommendations and their acceptance consequences above remain for INT adoption and independent contract review. The designer does not mark this draft approved.

## INT disposition before independent contract review

The Codex INT adopts the designer recommendations under the standing user ruling: Q-F342-1 option A, Q-F342-2 option B with F-X355, Q-F342-3 option A with its actual K4 limitation retained, Q-F342-4 size S and Q-F342-5 option B. These are decisions for review, not self approval or passed evidence. F-X354 and F-X355 are already registered in `1e0fedae`, and their registration policy passed 256 tests with 2 skipped.

The exact revision 2 intentional one-entry hash delta is accepted for explicit independent review under verify step 5, never baseline re-recording or a literal unchanged check claim. Every additional or unexplained delta still fails. The plan remains draft until independent contract review reaches zero defects and zero smells. Actual claim-Base readiness, asserting implementation RED/GREEN and all final riders remain required.


## Revision 3 contract remediation

Independent `.claude/reviews/F-X342-design-contract-pass-1.md` reports 2 defects, 0 smells and 1 nitpick. D1 and D2 are inside the adopted A5/A9/Q1 contract, not new outside product findings or scope changes. The original revision 2 prototype and all evidence remain retained. The INT has registered their acceptance follow-up as Q-S961-INT-68 and Q-S961-INT-69 against F-X342 in the shared intake record. They remain open pending actual design closure and approval. F-X354 and F-X355 retain their separate scope.

| Review item | Revision 3 answer | Required actual evidence |
|---|---|---|
| D1, legal producer attributes corrupted | The helper removes only the targeted namespace lexical span and one immediate separator byte. It leaves all unrelated root attributes, whitespace, quote delimiters, escaped values and descendants byte for byte unchanged | Fresh old-bad-prototype consumer RED and revised public oxml/Native GREEN are observed and asserted. All five lexical direct guards and Source controls pass. Remaining revised-source broad gates are recorded separately as they finish |
| D2, retained paragraph borders bypass helper | The retained border carrier uses the same helper after its existing merge and before source transport accounting, with no new border-edit policy | Sixteen fresh RED/GREEN controls complete and are asserted. Twelve Word-border cases lose only their redundant declaration, four foreign cases keep rebinding, and every producer/payload, edited-border and reopen check passes |
| N1, stale F-X334 status | F-X334 has an approved revision 4 contract. Actual implementation, ancestry and consumer claim re-pin remain separate pending facts | Historical probe runs remain F334-free observations at their actual source pins |

The same prototype tree `/private/tmp/s961-f342-codex-design/proto` keeps its same exclusive `proto-target`. Before mutation, all 358 revision 2 input files were rehashed and copied to `R3/old-inputs`, and its target was APFS-cloned as `SCRATCH3/old-target-artifacts`. That clone is an artifact archive and is never assigned as a Cargo target. Its identified lib/regression artifact hashes were checked against the revision 2 receipts. The Base tree and target remain untouched. This preserves the old bad producer for actual same-input RED and retains the original review's producer identities.

The corrected clean product source is `text.rs` 2ca14aeb3f0da9a75338ca3ea9a6b13ef242dd0c96d92a027a86c3b9dcba0f62 and `paragraph_properties.rs` 64f21c68769376bb48d31692ebd3312281e1bdc8bede2921d3caf6b7f7a10529. The actual test tree adds only the retained original 120-leg example and an appended test-only challenge carrier in the existing text file. Its 359 input hashes are frozen in `R3/FROZEN-INPUTS.json` before Cargo, and source freeze was handed to the INT before build. Each actual result retains cwd, explicit manifest, same target, actual child exit, source guard, log hash and selected artifact fingerprints. Toolchain 1.97.1, locked/offline/jobs 2, stack 8388608 and semantic TEST/DEV opt-level 1 are unchanged. PYO3_PYTHON is the exact pinned 3.12 interpreter. The initial driver omitted the pinned interpreter directory from generic PATH selection, as disclosed below. It does not claim that every generic Python child used 3.12. No timing, RSS, native or final integrated claim follows.

Fresh old-prototype consumers compile and run against the archived read-only producer libraries with actual child exits 0, explicitly asserting the reported product failures rather than treating their catch-and-report exits as GREEN. Opaque and tabs fail lexical validity or Native save on the mixed-quote producer attribute, while retained borders save with their redundant declaration. Sixteen fresh border observations cover ordinary/scoped publication, both edit orders, unchanged and edited selected borders, duplicate retained carriers and foreign Word rebinding. All old cases save and reopen with producer/payload retained, but all twelve ordinary Word border cases retain one or two redundant declarations. The four foreign cases retain their required declaration. These actual observations are retained as RED, not proposed examples.

The first revised-source whole oxml lib run actually exits 0, with 1321 passed. It includes the original 1319 tests and two new challenge functions. They assert five root lexical shapes across no-frame, foreign-Word-frame and Publication states, plus Source opaque/tabs/border carrier preservation. These are fresh revised-source results. The later actual revised-source results below complete public consumer GREEN, the original corpus, library/regression checks, meaningful negative controls and two-leaf hash accounting. The whole integration run retains its interrupted renderer and disclosed environment debts. Historical revision 2 counts above remain historical only.

The revised-source Native whole lib now actually exits 0 with 1218 passed and 13 ignored. All 1231 named outcomes and ignore reasons equal revision 2, with matching TEST profile/features/rustflags and a new identified artifact (`R3/NATIVE-LIB-COMPARISON.json`). The final source guard for this stage passes. This is an actual revised-source execution, distinct from reuse of the unchanged Base observations.


The fresh revised public oxml and Native consumers now actually compile and exit 0, with asserted GREEN product observations on the same original carrier source: every produced XML attribute set is valid, all expected reparses and Native saves/reopens succeed, and the redundant border declaration is absent (`R3/CONSUMERS-GREEN.json`). Their producer library hashes are retained separately from the old bad archived hashes. The sixteen expanded Native border controls also complete with actual exit 0. All twelve Word-border cases now have zero redundant Word declarations, including edited and duplicate carriers and both edit orders. All four foreign cases keep their required rebinding. Every producer spelling, unknown payload and edited-border assertion passes (`R3/BORDER-COMPARISON.json`). These are asserted actual RED/GREEN transitions, not caught failures reported as success.


Revised-source hash accounting is now complete with actual checker exit 1, exact two-leaf byte-deletion proofs and all 49 baseline entries unchanged. Revision 2's four-tabs-only declaration is historical and insufficient for the corrected border route. The current two-leaf declaration remains explicitly pending independent expected-delta review and final integrated qualification.


### Generic Python caller correction

The first revised whole runs retain their actual environment. PYO3_PYTHON points to exact 3.12, but generic `Command::new("python3")` selects system Python 3.9.6 because the driver omitted the pinned Python bin from PATH. The wrapper interpreter used to orchestrate the initial runs is separately recorded as Homebrew Python 3.14.7. Neither is silently described as pinned 3.12 execution.

Actual direct reproduction of the conformance self-test under system 3.9.6 exits 1 on `import tomllib`, while pinned 3.12.13 runs its 15 tests successfully with exit 0. The Rust integration conformance caller is then actually rerun with generic `python3 --version` verified as 3.12.13 and passes its one named test. The Native chart-pixel caller is likewise actually rerun under corrected selection and passes one named test. These command identities and exits are retained in `R3/PYTHON-CONFORMANCE-CORRECTION.json` and `R3/PINNED-PYTHON-CALLERS.json`. No product source changes follow from this orchestration correction.

The regression file's generic Python helper belongs to an ignored oracle-capture case, so its actual active Rust outcomes are unaffected. The first whole integration run is not relabelled green or combined arithmetically with the focused correction. Its generic-Python public-authoring case, the renderer callbacks and final integrated Python/oracle qualification keep their actual environment and completion state. In particular, a historical failure name does not establish that its new diagnostic has the same cause. Revised hash accounting and the focused correction use the explicitly pinned interpreter.


### Revised integration result and renderer debt

The first revised whole integration process actually exits 101 with 586 passed, 7 failed and 8 ignored across 601 named outcomes. Its identified artifact and final 359-input source guard are retained. The failures comprise one legacy export case, two conformance cases that fail to import `tomllib` under actual generic Python 3.9.6, and four explicitly interrupted renderer cases. The correctly pinned conformance caller passes separately, and that follow-up is not arithmetically relabelled as a green whole run.

The four task-owned `soffice` launchers were sleeping for about 26 minutes with less than one second CPU each. Their exact PID ancestry was verified against this integration process before SIGTERM. Full live argv was not captured and is not invented. Read-only inspection of the source constructions and retained task directories proves four different real profile and output paths. Every output directory is empty, and startup logs contain LaunchServices/XPC Connection invalid diagnostics. The reconstructed UserInstallation arguments are explicitly labelled reconstructed. No shared-profile collision or product defect is demonstrated. No directory cleanup was performed. The four renderer controls stay interrupted/unverified final qualification debt (`R3/RENDERER-INTERRUPTION.json`, `R3/RENDERER-PROFILE-INSPECTION.json`).

Strict clippy for the two library targets actually passes, and rustfmt check for both changed source files passes (`R3/STYLE-CHECKS.json`). Neither an all-targets clippy run nor a full workspace gate is claimed.


### Revised negative controls and exact restore

The INT granted the second source-writing slot after F-X337 was frozen. Only the existing prototype tree and its own target were used. Every variant starts from the reviewed revision 3 bytes, authenticates all other inputs, and records exact mutated source hashes, commands, logs and artifacts. The complete fixed target was first APFS-cloned as an artifact-only archive, and all named whole-test artifact hashes were checked against it. The archive is never assigned as a Cargo target.

- K1 ignores held bindings on retained run roots. Actual process exit 0, semantic RED in exactly 52 of 120 public legs.
- K2 disables the property namespace helper. Actual process exit 0, semantic RED in exactly 16 public legs.
- K3 wrongly strips every held root declaration, with surgical byte-span removal retained. Actual process exit 0, semantic RED in exactly 2 public legs. This isolates namespace meaning without reintroducing D1's attribute reconstruction.
- K4 removes the no-frame/foreign-Word guard. Actual public process exit 0 with zero changed corpus legs, preserving that limitation. The actual focused oxml guard process exits 101 with both `lexical_bytes_and_frames` and `source_property_children_keep_their_closure` failed. It is direct-layer RED, not a fabricated public failure or whole-function equivalence claim.
- B1 removes only the new border-carrier helper call. Actual old public corpus has zero changed legs, exposing why it did not catch D2. The independent expanded Native consumer exits 0 while explicitly reporting the namespace-contract failure in all 12 Word-border cases. All four foreign controls, producer bytes, opaque payloads, edited borders and reopen checks remain correct. This is the precise branch negative control, not a product success inferred from its catch-and-report exit.

Exact restoration is then verified across all 359 frozen inputs. The original corpus actually runs again with all 120 legs unchanged, both focused guard tests pass, and all 16 expanded border controls pass with zero Word-declaration failures. `R3/mutants/SUMMARY.json` retains the actual distinct public/direct results and final source identity. No fixed-candidate correction was needed during the mutant window, and no unaffected whole suite is replayed after restoring identical source.

The restored oxml test artifact differs in bytes from the initial whole-test artifact, while Native lib, regression and integration artifacts retain their recorded bytes. Rather than promoting its old artifact execution, the fast complete oxml suite is actually run again on the restored artifact: 1321 passed, exit 0. The source, toolchain and profile are unchanged (`R3/POST-RESTORE-OXML-RESULT.json`). No heavy Native or regression suite is repeated.


## INT approval, revision 3

The INT approves this contract after independent pass2 reports0defects0smells0nitpicks, report SHA-256 `6c78124181c4165234df1fba8ead8c266b64a176493d92cd046ee7ce4040af29`. Q-S961-INT-68 and Q-S961-INT-69 are closed for design remediation, with actual shipping implementation and its own microscope still required. The exact two-leaf feature_showcase/report declaration is adopted under the standing user ruling and independently reviewed here. Keep all49baseline entries unchanged, retain the actual checker exit1, and fail every additional unexplained delta. This is contract approval, not completed implementation, a provider checkpoint or final acceptance. Claim-Base re-pin and all stated local and final gates remain due. The pending public-authoring conformance caller is not covered by the passing self-test or chart-pixel caller.

## Actual claim-Base provider reconciliation

The formal worker is work/f-x342-codex at claim Basea76009fc92116a84a3e9ad875007984f50716237, with actual F320 completion and current F334/Q88/F337/F340/F361 providers. All358 original inputs matched the claim preflight. Lower text893dc32e and pPr9691f6d3 exactly match the approved original product. Historical numeric corpus pins above belong to their stated design Base. The actual claim repeats all120 input legs, all1205 parts and all32 order verdicts with identical original raw XML literals.

The actual claim Base differs from the historical Base only in four TOC legs because the integrated providers already removed bookmark declarations and repaired ns0 TOC resolution. Their separate current Base/fixed vectors are retained in PROVIDER-PIN-UPDATE.json. Only those four expected leg blocks are re-pinned. All other116 leg expectations, every original fixture and all32 order expectations remain unchanged. No failure is converted into desired output.

| Current leg | Actual claim Base main bytes/hash | Actual F342 fixed main bytes/hash | Attribution |
|---|---|---|---|
| T1-toc-w |1332 d83a365a, clean |1332 d83a365a, clean | Already integrated provider, unchanged by F342 |
| T2-toc-then-add-w |1729 cbb6903c, two redundant tabs declarations |1587 83dd7586, clean | Existing provider bookmark cleanup plus actual F342 tabs deletion |
| T1-toc-ns0 |1495 17718d88, successful2entries and clean |1495 17718d88, successful2entries and clean | Already integrated provider fixes former refusal, unchanged by F342 |
| T2-toc-then-add-ns0 |2110 eac0fa9d, four redundant run aliases and two tabs declarations |1676 418e379a, clean | Current provider admits output, actual F342 removes only six redundant declarations |

Actual original-product public assertions are semantic RED after a successful build. Fixed initial product compiles successfully, all five public lexical cases, all16 border cases and all three F320 tests pass. F320's failing Base test differs in exactly18 of61 rows and its other two controls pass. All68 changed corpus parts differ only by deleting declarations inherited at that exact position, independently checked across all1205 parts, with1137 byte-equal. All32 fixed order verdicts are equal. The initial fixed corpus assertion retains only these four stale historical-provider mismatches. Actual post-pin GREEN and the two new direct guard tests remain separate observations, not invented results.

One initial test-port build failed before any semantic execution because three normalized_value calls omitted the pinned quick-xml0.41 XmlVersion argument. Only those test arguments were corrected to Implicit1_0 after inspecting the old deprecated delegate. Original failed logs/inputs are retained without RED credit. The replacement actual Base build and semantic results have their own artifact and source identities. No product code changed before that genuine Base observation.

HLD04's approved retained-run exception is removed and the exact shared writer rule is documented. The approved historical F320 S1 annotation is appended without changing its completed historical evidence. This plan remains approved. Independent implementation review, actual scoped final source checks, mutants/restoration and every final integrated rider remain required. No broad/harness/native/oracle or baseline qualification is inferred from these local observations.

## Formal local gate and frozen Source handback

All local observations below are actual formal-worker executions. Cargo uses the pinned Rust1.97.1 toolchain, absolute UV Python3.12.13 with generic python3 verified3.12.13, pinned oracles, locked/offline/jobs2, stack8388608 and consistent semantic DEV/TESTopt1. No timing/RSS, rendering, installed binding or native Word acceptance follows. The physical worker owns only `/private/tmp/rdocx-s961-f342-codex-target`, never an old prototype or archive target.

Successful current Base build is followed by semantic assertion101 on the original120-leg corpus, all five lexical and16 border cases and the re-pinned F320 test. Exactly18 of61 F320 rows differ, while its other two tests pass. Twelve Word-border cases reject redundant declarations and four foreign controls preserve their required binding. The separate initial test-port compilation failure has no semantic credit.

The repaired source passes all120 public legs, five lexical cases,16 border cases and both direct guard/Source tests. All1205 parts are equal after redundant-declaration removal and independently differ only by a subset of declarations inherited at their exact positions, with1137 already byte-equal and68 changed. Every32 order verdict is equal. All40 original raw XML literals remain exact. The source formatter changes no lower production prefix, pPr source, NativeDoc18-pin source or input literal. Only the four explicitly proved current-provider blocks are updated, all other116 leg expectations unchanged.

All-target/all-feature check and strict Clippy for both affected crates pass. Full fmt check, prose,26adapters and diff check pass. These actual source-bound receipts precede the mutation window, and their complete358 compile inputs are restored byte-for-byte afterward. Final metadata prose/diff is checked separately. No unaffected broad suite is repeated.

| Actual shipping-source negative | Actual semantic observation |
|---|---|
| K1, ignore held run bindings | Build0, asserting public test101, exact52 changed legs |
| K2, disable the property helper | Build0, asserting public test101, exact17 changed legs: historical16 plus newly admitted current-provider T2-ns0 tabs |
| K3, strip every held binding | Build0, asserting public test101, exact2 namespace-meaning failures |
| K4, remove no-frame/foreign guard | Public corpus0 with zero changed legs. Direct build0 and asserting two-test group101,0passed/2failed |
| B1, bypass only border helper | Old public corpus0 with zero changed legs. New asserting border test101 with all12 Word cases failing and all4 foreign controls passing |
| Exact restore | All358 inputs match the fixed source. Actual rebuilt public corpus and lexical/border tests0, separately rebuilt direct two-test group0 |

The initial fixed Native F320 artifact remains applicable at its exact unchanged NativeDoc and lower-production prefix boundary. It is not relabelled as an execution of the later full358 test-source manifest after formatting and provider-only regression pins. Post-pin, direct and final-restored artifacts have their own source/profile/executable/log receipts. No compilation failure, observer wrapper0 or unchanged public K4/B1 corpus is called a mutant kill.

The original expected two sample XML deltas were independently reviewed and adopted during design. Their full byte-deletion definitions remain in Hash harness. All49 baseline bytes remain unchanged. Actual final integrated checker/accounting, A11 whole suites, Source/resource/schema/risk, Python/CLI/WASM/bindings, native/Word16.115, hosted CI, three-host SemVer, RSS/timing and full sprint verification/review remain pending. F354/F355/F357 keep separate actual acceptance. No status, ledger, baseline, commit, push, prepare or independent review is performed by this Source handback.


## Implementation microscope pass1, Q-S961-INT-96 and Q-S961-INT-97

Independent nonauthor report c5362bb9 has2 defects,0 smells and0 nitpicks. The INT fully read the report and adopts both recommendations under the existing F342 Publication/Source and same-prefix/decoded-URI contracts. No duplicate feature or new Source/API/allowance scope is created. New runtime challenges are UNEXECUTED, static findings are not semantic RED. Preparation and LOCAL completion are blocked until remediation and repeated independent microscope reach0 defects0 smells0 nitpicks.

Q96 is code-microscope D1: an actual Source paragraph clears inherited scope but installs its own emitted frame before retained pPr replay. A frame alone is not Publication authority. Preserve actual write role through every retained-property path and keep complete Source opaque/tabs/border bytes under the real frozen-input source_model_paragraph route and a nested Source paragraph caller. Retain intended Publication omission, malformed/foreign controls, original producer lexical bytes and all Source work/authority/error rules. Test through the real Source path, not only a direct property writer beneath an empty frame.

Q97 is code-microscope D2: held frames contain decoded URIs while run-local drawing records retain lexical character references. Compare decoded namespace identity and keep the original lexical value whenever declaration remains required. Use the existing admitted retained drawing carrier under actual emitted same-prefix literal/decimal/hex equivalent bindings, with absent/different/rebound/other-prefix controls and ordinary/story consumers. Do not conflate URI identity with raw spelling, normalize unrelated bytes or add a new validation/refusal policy. F355 late-restored-scope debt is separate.

Before either correction, earn compiled semantic RED against the actual reviewed bad working producer7ee7ccc3/64f21c68 plus new assertions. The original claim Base predates these introduced defects and must not be falsely labelled failing these new guards. Preserve all initial358 identities, original120/1205/32 and40raw fixtures/116unaffected expectations, exact18F320 rows and four proven provider re-pins. Record actual per-boundary outcomes and new precise negative controls, restore exact final358 and rebuild. Refresh only earned affected gates. Existing valid prior proofs retain their exact applicability, never relabelled as a changed full358 execution.

HLD04 must state Source-role conservatism despite an emitted frame and decoded identity with preserved required lexical declarations. No additional HLD file or public API is selected. The two reviewed sample XML deltas, immutable49baseline, pending literal checker, all A11/current Source/resource/binding/Python/CLI/WASM/schema/native/Word/CI/SemVer/RSS/risk/final verification/review/delivery obligations remain. No broad per-worker final rerun or baseline write.

### Normal remediation1 implementation checkpoint

The exact INT Q96/Q97 fragment above remains binding. The two existing private
positioned-property replay functions now carry `XmlWriteRole` to all four
calls of the existing deletion helper. Its additional private role argument
protects Source even beneath an actual emitted paragraph frame. This is an
internal transport correction, with no new public API or Source authority.
Run-local namespace tuples retain both lexical spelling and decoded identity.
The same namespace attributes were already decoded by their existing validator.
The held-parent comparison uses decoded identity, while required declarations
keep their original spelling and the existing validation/refusal policy.

New assertions are in the existing lower text test module and existing Native
regression entrypoint only. No additional test file or module is selected.
Actual reviewed-BAD builds succeeded before semantic RED. All six Word Source
outputs lose their own declaration on BAD, across frozen-input paragraph and
nested table Source callers. Foreign Source and intended Publication controls
remain valid. Duplicate known property profiles are explicitly refused by the
existing checked-input parser, rather than claimed as semantic defect RED.

Q97 tests observe actual emitted scopes, including an SDT-owned rebind to
`urn:other`. A p-owned requested rebind was dropped by the existing supplier,
so that failed setup is retained and supplies no rebind proof. All nine URI
spelling combinations are observed. Six nonliteral-local equivalents fail in
the lower writer and ordinary Native consumer on BAD. The story consumer was
already correct on these cases. Source URI closure remains unchanged. These
are distinct actual per-boundary outcomes, never a claim that every row was
initially failing. Remediation receipts, failed setups and immutable artifacts
remain separately under the formal evidence `remediation-1` directory.

The new lower and Native assertions pass on the corrected shipping source.
Original corpus, exact pins, precise shipping mutants, final restoration and
scoped gates are now observed below. Independent microscope pass2 is clean. Reviewed integration remains
required. All final riders and reviewed baseline/delta conditions remain pending.

### Normal remediation1 frozen local evidence

- [x] Reviewed BAD production preserved exactly before new tests, actual successful lower and Native builds followed by the new semantic failures.
- [x] Source role retained through all four property replay branches, complete six Source byte assertions, foreign and intended Publication controls.
- [x] All nine equivalent URI contexts, six required-binding controls including actual SDT rebinding, three Source URI closures and both Native consumers pass. Story equivalents retain their already-correct attribution.
- [x] All original120 assertions and1205 serialized parts,32 order verdicts, five lexical and16 border cases, plus all three F320 tests pass without any expectation edit. Every one of1205 parts equals the initially reviewed restored output byte for byte.
- [x] Actual full shipping R1 Source-role and R2 raw-URI negative controls compile and fail precise semantic assertions. Refreshed K4 preserves the role guard and fails the old lexical/frame guard test. Every variant restores all358 inputs exactly.
- [x] After restoration, successful Cargo artifact production and execution: lower all four tests, original public corpus, lexical/border/new public assertions and all three F320 tests pass. Current affected all-target/all-feature check and strict Clippy, formatting, prose,26 adapters and diff check pass.
- [x] Independent implementation microscope pass2, with zero defects, zero smells and zero nitpicks.
- [ ] Reviewed integration and every original final acceptance rider.

R1 and R2 each run all four lower assertions with three passing and one failing.
R1 fails exactly opaque/tabs/border through both Source callers. R2 fails six
nonliteral-local URI equivalents. Its actual Native rebuild fails the same six
ordinary equivalents while story and required-binding controls pass. The new
K4 frame-only mutation has three passing and one failing lower test. The initial
K4 zero-pass/two-fail outcome stays historical. It is not repeated at current
source, where the new independent role guard protects Source.

Historical K1/K2/K3/B1 shipping observations retain only their stated policy and
fixture applicability, not a claim of current full358 execution. K1 concerns
the held-binding omission for the unchanged literal-URI fixtures. Their decoded
identity equals their lexical identity, and the property-only role correction
does not change its run decision. K2's helper bypass returns the same raw bytes
before either old or new role checks. K3's decisive V7/V9 ordinary Publication
cases retain their own foreign binding and live property declarations. B1's
selected border bypass already retained the source carrier in either version,
so the role correction adds no new behavior to that bypass. The corresponding
initial sources, binaries,52/17/2 changed public sets and12 Word border failures
remain immutable. Current fixed all1205 part equality and unchanged original
fixture/expectation prefix are additional applicability checks, not new mutation
runs. New D1/D2 states and the affected K4 guard are tested freshly above.

Normal remediation is addressed with local evidence and independent pass2
closure of Q96/Q97 implementation. Plan remains approved, feature remains in-progress and no
LOCAL integration checkpoint is claimed. The full workspace/A11, current Source
and resource union, bindings/Python/CLI/WASM/schema/native/Word/hash49/CI/three-host
SemVer/RSS/risk and final verification/review/delivery obligations remain pending.
The literal hash checker is not credited as green and the49-entry baseline is
unchanged. The two reviewed sample XML deltas remain the only permitted deltas.

## Final acceptance preparation

The INT fully read independent code microscope2, SHA-256
`7bd356965e64c48ba00cb7394fbdcf70c0c2197a8698b668f5e465971045e293`,
and authorized metadata-only preparation. Its actual zero defects, zero smells
and zero nitpicks close Q96/Q97 implementation. The reviewed source/test/HLD
bytes and all358 compile inputs remain unchanged. Applicable scoped observations
are consumed without new Cargo, target, sample or broad test runs.

The genuine LOCAL regression evidence is public120/1205parts/32order verdicts,
four lower guards,30 URI rows, five lexical and16 border cases, and all three
F320 tests. Reviewed BAD semantic RED, original claim RED, current fixed and
restored GREEN and precise shipping controls remain separately attributed.
Historical K1/K2/K3/B1 domain applicability and refreshed K4 three-pass/one-fail
are preserved exactly. This preparation is sprint-final-acceptance, with no
completed status, LOCAL integration checkpoint or delivery ledger claim.

Plan remains approved. All A11/current integrated Source/resource/risk/native/
Word/bindings/Python/CLI/WASM/schema/hash49/CI/three-host SemVer/RSS and full
verification/review/final-delivery debt stays pending. Hash49 is immutable and
its literal checker is not GREEN. Only the reviewed two sample XML deltas are
declared, feature_showcase four tabs plus three borders and report one border.

The actual reviewed implementation commit is `644b3f7ff29218bfa8112470523d9f70fda8606c` with subject
`F-X342, omit redundant retained namespace declarations` and the required
Tests and Harness trailers. The structured handoff Head names this ancestor.
Only preparation metadata follows it. Source/test/HLD bytes remain exact to
independent pass2. Reviewed integration and all named final debt remain pending.

## Actual integrated genuine LOCAL namespace provider

Source644b3f7f/prepared e4743137 integrates 0b24731dd37d4d2bf0543679e3db387e692dd4dc. Actual merged canonical Source is authenticated by all358 inputs. Both builds0, all24 focused assertions pass: four lower role/URI/frame guards, public120/1205parts/32orders, three lexical/border/URI tests, allthree F320 tests, five F364 and eight current Source/copy-ledger controls. Reviewed policy256tests2skipped0 in72.968s. No elapsed value is performance qualification.

No product semantic conflict. Exact canonical Q96/Q97 contract and newer F364 scope/child-state helper remain. The named genuine LOCAL namespace provider checkpoint may satisfy formal dependency edges only when the consumer Base contains this source ancestor. Plan remains approved. All A11/current integrated Source/resources/schema/bindings/Python/CLI/WASM/native/Word/hash49/CI/three-host SemVer/RSS/timing/risk/full verification/review and final delivery remain pending. Literal hash checker is not GREEN. Only the two exactly reviewed sample XML declaration deltas are permitted, with baseline49 unchanged. Delivery ledgers wait for final acceptance.

Actual LOCAL completed-state policy passes256tests with2skipped, exit0 in79.759s, after reviewed-state policy passes256with2skipped in72.968s. Source358 remains unchanged. These elapsed values are orchestration provenance, not RSS/timing qualification. Final debt and approved-plan status remain as stated.
