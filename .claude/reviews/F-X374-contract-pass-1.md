# F-X374 independent contract review pass 1

**Mode**: independent read-only design contract review
**Verdict**:1defect,0smells,0nitpicks
**Recommendation**: revise copied header/footer companion selection and remap wiring before approval

Reviewed the entire sole plan SHA256 `24fd0f6a8de60397496097c2a23727ac21b49a675548ad6f794192f6510e461e` at canonical `fec3bb960c95c39f7ba4a5df2866e50394cc5c47`, against AGENTS, CLAUDE, WORKFLOW, canonical design/risk/composition guidance, current insertion/append/import paths, comment owned-graph and importer paths, relevant HLD clauses, F292/F316/F318/F319 contracts and the pinned PR448 intake. I authored neither this plan nor its proposed product implementation. Root granted these two review files after the unrelated F348 review ended. No implementation, plan, source, status, scratch evidence or target was changed. No product, policy, controller, observer or Cargo execution occurred.

## Defect

### D1, Wire the final comment/note maps into selected copied header/footer owners

**Citations**: `.claude/plans/F-X374-design.md:77`, `.claude/plans/F-X374-design.md:79`, `.claude/plans/F-X374-design.md:81`, and `.claude/plans/F-X374-design.md:137`.

The plan includes actual copied internal header/footer owners in its mandatory source union and explicitly says a reply anchored there can travel when that owner is already a selected section dependency. It then leaves subsequent namespace/identity/relationship remaps unchanged. The current source does not have the required comment-map flow into those copied owners.

At `crates/rdocx/src/field.rs:6817`, the importer allocates and patches copied header/footer stories with the joined bookmark/other identity map. At `:6840` through `:6866`, it subsequently prepares and imports comment definitions and allocates their fresh comment IDs. The final comment map at `:6868` is applied to the selected main XML at `:6872`, to note copies at `:6881` and to the canonical main model at `:6905`. It is not applied to copied_stories. `allocate_copied_story` at `:7696` uses `remap_fragment_xml_identities`, whose actual allocation loops at `:15194` through `:15227` cover bookmark, content-control, drawing and bookmark-name identities, not the later comment-definition map. Existing note-reference selection starts from selected main and comment XML at `:6165` through `:6177`. The recursive companion discovery at `:8164` walks notes/comments from its input, not the separately discovered copied header/footer XML.

A concrete missing discriminator is a selected body root whose complete reply anchor is in a selected internal section header or footer, with source comment IDs colliding with an existing destination thread and an unrelated destination header. The source union can prove that every atom travels, while the transported header still uses the old comment ID and the definitions receive fresh IDs. This violates the preservation promise or reaches the new postcondition as a refusal of the very selected-owner state the plan says it supports. A validator or final reopen alone cannot repair that producer/consumer mismatch. References introduced only through a selected copied owner also need an explicit discovery disposition, rather than an assumption that the main-only seed already selected them.

Specify the exact existing importer stages that produce the complete selected-owner companion set and apply the final comment and applicable note ID maps to every actually copied selected owner. Preserve each source StoryId/part and the old General/rich policies. Do not add another copier, global relationship lookup or invented graph admission. Add a colliding-ID header and footer case to A374-3/A374-6, checking actual remapped markers against copied definitions, source/destination owner-specific relationships, and unchanged unrelated destination owners. If any selected-owner state remains unsupported, name that concrete atomic refusal and reconcile the preservation promise explicitly before approval. The present instruction to retain the subsequent remaps unchanged does not close this path.

This finding is a design dataflow gap, not a newly executed canonical reproduction or permission to change another story. No F-ID, question or source repair was registered in this review.

## Smells

0smells.

## Nitpicks

0nitpicks.

## Other contract findings

The three public Native consumers retain their existing infallible signatures and staged expect boundaries. Empty insert, clamped index, empty append numbering/style work and empty break-append are distinguished. The append mode preserves the old bundle/style first-error and destination-wins style graph rather than silently replacing it with insertion's renaming/effective-default policy. The proposed enum has actual callers and does not create independent unconsumed boolean combinations. The declared unused-numbering pruning remains an explicit intentional difference requiring its discriminator and reviewed output statement.

The Native imported-comment admission keeps the finite markerless/point/pair/full descendant domain and requires a real owned graph and complete selected physical inventory. General/Python/rich strict count refusal remains separate. Selected commentsIds/commentsExtensible and untransportable selected root payload receive an explicit operation-specific transport refusal, while unrelated entries and existing destination metadata stay untouched. This does not pretend that the existing comments/commentsExtended copier transports modern durable identity. The modern-present negative and absent positive remain required. New namespace, count or graph checks cannot replace existing bookmark/malformed first errors.

N1/N2/N3 are mapped to actual consumers and acceptance rows. Donor comment movement, broad cell consumption and historical timing/gate claims are not adopted. Actual predecessor/fixed regression, failure atomicity, saved/reopened graph, installed Python held views, semantic mutation, independent microscope and final SDK/Word/resource/hash/SemVer gates remain pending. The plan does not infer Word behavior from its own parser or claim that a successful native helper proves Python publication.

## Input identities and limits

The source pins still match the plan: document.rs `6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87`, field.rs `a90eaa01477d64fbde3b6c4f7926a465adf8587fc89d97eecdcc7d2e7f8982d3`, comments.rs `793ce2d3629ea24dcd0ad72ea5ebf0ce3e072c7bad998202e2fbecd584055daf`. PR448 intake manifest remains `d9d154ab6a96397174868ab0d102cbef3d32dd58207dd5a1c806b22f9b2e7eeb`, with head `77c101edd5a8394daf9a993aaa0154285cdb7e4d` and base `eb980e94c8ae1f8b42612f918482bc627e0141a0`. Raw body SHA256 is `c60fb4d85689f14ed52145b69d3dcde2d461161df502caec74abc5b865297869`.

This is static contract review. Fixture admission, compiler correctness, exact new refusal outcomes, real Source accounting and runtime graph preservation are unexecuted. Return to INT for normal remediation of D1 and another independent pass. No remediation is part of this pass.
