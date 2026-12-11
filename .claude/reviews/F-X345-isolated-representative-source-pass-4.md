# F-X345 isolated representative source, pass4

**Reviewed**: Frozen Source3 to Source4 delta, two existing carriers,48799-byte forward patch and exact inverse. This is the explicitly authorized isolated design representative review, not ordinary feature completion. F345 remains draft, pending and unclaimed.

**Verdict**: 1 defect,0 smells,0 nitpicks.

## Frozen input and authentication

Read the Source4 HANDOVER first. The packet is `.claude/scratch/F-X345-draft-reader-timing-revision-20261202/REPRESENTATIVE16B-EXPERIMENT4/`. Its13-member manifest is1726 bytes SHA256 `cde9cf076e4af044ff3b224b0707b56e757fd5687d44f8e1ce2159a5beec149d`. Authenticated every member and21 input pins, then all360 source files,106935512 bytes,0644 modes, and the immutable Source3 source set. The Source4 source manifest is69959 bytes SHA256 `a8029bc6b02fb265154187ffd7950ebfdd5d543d9969e6a898668577cb4bbd94`.

M below is the frozen `REPRESENTATIVE16B-EXPERIMENT4-SOURCE/crates/rdocx-html/src/markdown.rs`,121273 bytes SHA256 `d84e16410e0ae4bfebaec9790f30cd05e8c7dd870d0ee2945fd3c4ca1b97df39`. N is that source root's `crates/rdocx/tests/regression_test.rs`,45422093 bytes SHA256 `c904c61cab9fc20294212d6b12360eb25e99ea446ccb600df33165af4f588bf5`. T means the same frozen source root's `crates/rdocx-oxml/src/text.rs`. Only M and N differ from Source3. Independently applied the complete forward and inverse hunks in memory using actual LF line coordinates. Both reconstruct the full respective source files exactly.

The canonical draft is93951 bytes SHA256 `63d9d791f2473d3b8dd67a9baa9ab042fc8ff87d52f3620dfb23dd3faa495072`. Read its operative main contract, current-provider and representative amendments, Q2305 adoption, canonical microscope command, generated adapter and WORKFLOW. HLD14 F345 and HLD10 current Markdown/Field/code contracts were consulted. Historical sections do not supply current runtime acceptance.

## Defects

### D1, fenced dispatch changes unrelated Simple Field output

`.claude/scratch/F-X345-draft-reader-timing-revision-20261202/REPRESENTATIVE16B-EXPERIMENT4-SOURCE/crates/rdocx-html/src/markdown.rs:270`

The fenced replacement sends every accepted run through `raw_run_reading`, including runs containing no Ruby. Its Field dispatch at M1182 calls `raw_field_reading`, whose selected current runs or fallback at M1125-1140 emit a Simple Field's display without the original plain-text visibility condition.

A concrete counterexample is an `HTMLPreformatted` or `HTMLQuotedPreformatted` paragraph containing only a checked `Field::from_raw` with `FieldForm::Simple`, instruction `MERGEFIELD Plain`, and one ordinary cached run containing `TEXT`. There is no Ruby in this input. Its New Simple source cannot satisfy `simple_field_source` at T29488, so the accepted view remains that run, as T30664-30685 selects. The old M270 `accepted.text()` reads `CT_R::text` at T19096, which calls `effective_projected_text` at T19101. That function at T14599-14612 deliberately returns no projection for New Simple form. The old raw code body is therefore empty. The new route emits `TEXT` from its actual selected result or original semantic fallback. A changed parsed Simple owner has the same issue once it no longer qualifies for unchanged raw expansion. This is a source-established output difference, not an executed test result.

The operative Q2305 contract explicitly requires preserving old non-Ruby output in `.claude/plans/F-X345-design.md:530`, reinforced by A8 and HLD14's existing-container boundary. The new old-output partner at M2626 covers direct ordinary Text, Break, Tab and specials, so it cannot detect the Field regression. The broader current Simple/Complex Ruby and scalar-fallback controls do not justify changing a separate no-Ruby Simple Field paragraph.

Reconcile this concrete boundary before compilation or acceptance. Preserve original raw block output for unrelated no-Ruby owners while adding the selected current Ruby path, or explicitly register and adopt the separate behavioral change rather than describing it as unchanged non-Ruby output. Add both fenced-style no-Ruby Simple partners, including New and changed parsed owners, so the chosen boundary is discriminating. Preserve all valid current-Ruby, override/refusal and raw-special controls. No production or test fix was made in this pass.

## Smells

0.

## Nitpicks

0.

## Checked without further findings

The four Ruby seats cover reference text, segmented collection, ordinary direct pieces and the outer-code branch. The Field reference and both paragraph fences reach real F349 preparation. Original requests use false prepared context, selected candidates and owned CT_P projections remain alive through synchronous traversal, and actual selected children reuse true context. Optional failure uses the original effective semantic fallback without retrying a failed candidate or reviving stored Ruby.

The shared Ruby collector at M1209 gathers actual emitted side pieces and distinguishes empty output from source-vector presence. Delimiters use containing marks, child explicit false survives the overlay, ordinary image resolution and declined optional cache work remain real, and raw code does not consume already escaped annotation. Reference iteration carries actual physical code context. New side/reference/preparation/image work is disclosed without zero-copy or constant-work claims. Fixed code/source-kind and block raw policies remain separate.

Inspected all five authored complete bodies, four independently authored XML partners,28 vector rows, actual current/Some/noncontiguous owner prerequisites, scalar override, real locked normalization refusal, explicit false marks, direct code/pieces paths, unresolved/resolved images, independent literal/reference expectations, headings, quote, numbering, table and both fences. The Native addition uses actual split, held owner, save/reopen and current annotation clear. Earlier setup failure remains an earlier failure. Nothing in this static review supplies admission, compilation, catalogue, runtime, reader or mutant outcomes.

Verified the entire45266836-byte old Native prefix is exact, including the old2574 selected bodies. Old lib.rs/sanitize.rs files and old Markdown test bodies remain exact. The prior imported Ruby body is unchanged. The existing checked-field sink changes are the expressly selected annotation-positive expectations and added same-current code/reference assertions, with preceding core/current/Some/owner and held checks retained. The full forward/inverse reconstruction also rules out hidden extra source deltas.

## Pending evidence and handback

Source4 is uncompiled and unexecuted. Source3's actual one PASS and two final annotation FAIL remain historical. Root must resolve D1, obtain an affected independent pass over the successor, then fresh-bind source/tools/dependencies/config/ENV and the exact two-binary five-body execution. Formatting, strict Clippy, the source-applicable focused old controls, the remaining combinations/mutants, actual provider completion and ancestry, scoped/HLD obligations and the final integrated external-reader/rider/sprint gates remain due. This review does not approve the draft, claim the feature or complete a provider.

Only this review report was written. No source, progress, plan, method, target, artifact, process, network, held or stopped-task operation, Rust/compiler/formatter or remediation was performed. The pass ends here and returns control to INT.
