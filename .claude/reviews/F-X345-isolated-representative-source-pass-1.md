# F-X345, isolated representative source, pass 1

**Reviewed**: Append-only representative1 delta, 7151 bytes in existing markdown.rs and 3486 bytes in existing regression_test.rs, three new complete test bodies in an isolated 360-file copied source epoch. No provider implementation is part of this review.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Custody and finite scope

Read REPRESENTATIVE16B-EXPERIMENT1/HANDOVER.md first. Authenticated all eight manifest members, actual manifest1040B SHA-256 dfdf4f1768ac5618c058ec0c2ee0be4a97959e36d540740ced1acffc9839b6e7, and every actual copied source file and0644 mode in SOURCE360.FINAL.json, whose SHA-256 is8682945ddfb8b7b64d13f69ecf48caf7589d0de1d7227396bf4d1935f3f27109. Both changed carriers have the complete baseline bytes as exact prefixes. The remaining358 files are byte-exact to REPRESENTATIVE16B-SOURCE. No baseline or old assertion was modified.

The actual before-test library check Root83248/6ec3a8 is evidence for the baseline only. These three appended bodies have not compiled, been catalogued or run. This review makes no annotation RED, preparation success, complete provider or prototype outcome claim. The sole F345 plan's explicit isolated representative allowance does not waive its later provider ancestry and broader matrix.

All source paths below are under .claude/scratch/F-X345-draft-reader-timing-revision-20261202/REPRESENTATIVE16B-EXPERIMENT1-SOURCE. The appended source is frozen and the author's lease ended.

## Defects

### Q-S961-INT-2299, current edit assigns the annotation and base child Fields in the opposite actual encounter order

Primary citation: .claude/scratch/F-X345-draft-reader-timing-revision-20261202/REPRESENTATIVE16B-EXPERIMENT1-SOURCE/crates/rdocx-html/src/markdown.rs:2226.

The new checked-field body constructs a Ruby with one checked Field in each side, then treats cached_field_mut(0) as base and writes BASE_EDIT at markdown.rs:2226-2228. It treats index1 as annotation and writes READING_EDIT at markdown.rs:2230-2232. The following independently expected base is BASE_EDIT at markdown.rs:2235-2239.

The actual callable source has the opposite encounter order. cached_fields_in_source_order uses run_cached_fields at crates/rdocx-oxml/src/text.rs:13928. That delegates through run_field_paths and collect_run_field_output. The latter pushes base Runs first at text.rs:15958, then annotation Runs at text.rs:15975 onto the same pending stack, which is consumed by pop at text.rs:15907. Thus annotation is visited before base. cached_field_mut at text.rs:13967 uses the same run_field_paths/run_field_at_mut traversal, whose Ruby edges are resolved explicitly at text.rs:4762. This is the real selected owner order, not the apparent order of the two vector assignments in the test.

Consequently, on reaching the edited iteration, the fixture edits the annotation to BASE_EDIT and the base to READING_EDIT. Its effective-base and selected-side assertions then contradict its own actual owners before the second preparation/annotation composition can be qualified. Any failure there would be an earlier fixture current-owner failure, not annotation omission. This is a static causal defect, not an observed runtime panic or a prediction that no earlier constructor can fail.

Recommendation: keep the authored two checked children and literal expected side values. Assert their actual encounter identities against the independently authored BaseChild/AnnotationChild instruction literals, then mutate the corresponding real side. For this frozen source, index0 is the annotation child and index1 is the base child. Correct only those assignments/labels and retain both Simple/Complex outer forms, the original/prepared/held typed owner assertions, current edits and synchronous collector call. Do not change the product traversal order, infer expected output from the traversal helper, accept swapped literal values or classify the bad-owner edit as semantic RED. Root reserved Q2299 for this finding.

## Smells

None.

## Nitpicks

None.

## Other aspects examined

The called API surface exists in the exact copied source. The Markdown test can access its same-module private collector, Marks, render_inline and imported CT_R/RunContent/HtmlInput types. prepare_field_display is crate-private in emitter.rs:19. Its actual traversal reaches Ruby child Fields through text.rs:15953 and preserves both Ruby-side paths, rather than a hypothetical preexisting API. Public Field::from_raw, current owner projection and cached result readers/mutators are present. Native Paragraph add_ruby/ruby/ruby_mut/ruby_position/split_ruby_base_run and Document::to_markdown are callable in this source. The Native body is gated by the selected html-import feature and has the required existing imports and fixture helper.

The first body requires Some preparation, checks the exact prepared candidate's effective display, inspects that candidate's real projected owner or authoritative nonordered typed runs, requires exactly one physical Ruby and the expected checked Complex child in each side, and passes that same prepared value synchronously to collect_field_segments. In the current collector, the successful ordered projection or proven nonordered cached runs select the typed route. There is no test-created substitute candidate. Its final Base-only assertion intentionally characterizes unchanged provider behavior. It does not by itself prove future annotation emission or kill an implementation mutated to always scalar-fallback. Those broader annotation-positive/mutant duties remain explicitly pending, so this setup body cannot be treated as complete representative closure merely because Base is right.

The direct imported body at markdown.rs:2282 uses independent schema-complete Ruby XML and independently literal BASE/READING values. It checks accepted base and actual typed physical sides before the final LBASE (READING)R plus two-newline reading assertion. It does not derive expected annotation from the provider. A failure in import/base/typing must retain that earlier stage classification, rather than being called annotation RED.

The Native body at crates/rdocx/tests/regression_test.rs:426018 uses actual authored and imported documents. Complete Ruby properties are supplied. The existing fixture helper builds and reopens a real document package. Current annotation/base edits occur through the Native mutable owner, with a genuine held Ruby clone. The actual splitter in paragraph.rs:1137 works on a private candidate and returns before installation on the invalid scalar offset. The body verifies both sides remain current after that refusal, retained original side values, actual current paragraph text, save/reopen and typed annotation presence. Markdown values are gathered before final independently literal annotation assertions, so lifecycle failures remain distinguishable. No helper manufactures annotation text as its own oracle.

No additional impossible callable type, fabricated source/owner, moved old assertion, source baseline mutation, premature runtime claim or added product fix was found in these other aspects. Preservation, structure, fixture staging and current-owner call paths were assessed within the three-body scope.

## Handback and evidence boundary

Return to Root and the author for a separate normal Q2299 fixture remediation and a different affected review. No source was fixed in this pass. After a clean source assessment, Root still needs actual baseline-qualified target/features/dependencies, nonzero exact catalogue discovery and complete bodies with honest stage-aware outcomes.

The remaining noncontiguous ordered imported Field, scalar override/refusal, full marks/code/reference/literal/empty/container, Native checked-Field composition, local mutants and external reader matrix remain pending exactly as the handover states. Three finite bodies cannot close those duties or provider completion/claim ancestry. Only this review file was written. No parent Native R6 review, source/canonical/progress/tracker edit, Rust/runtime, formatter, target, process or prototype execution occurred. END.
