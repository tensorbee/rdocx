# F-X389, Preserve final paragraph terminators through hyperlink comparison

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X388
**Test gate**: regression

Approved sole design with the implemented F388 LOCAL provider consumed before claim. F389 implementation, scoped local checks and independent microscope pass2 are now locally ready for sprint-final-acceptance preparation. Final integrated public, native Word, schema, hash, compatibility and sprint acceptance remain pending. Historical design and failed runtime epochs below remain attributed to their original source.

## Problem

`crates/rdocx/src/comparison.rs:15113` can publish a boundary-different matched paragraph as deleted plus inserted paragraphs inside one matched owner. At a physical container end the inserted paragraph's mark is the terminator. Reject cannot simply remove that final mark. The existing resolver retains its final-paragraph guards at `revision.rs:2808` and :2828. This is a source-supported mechanism description, not a current executed RED.

The existing body/control alignment publishers already express a deleted paragraph followed by a final inserted paragraph using next_kept_owner, mark_previous_paragraph and final_paragraph. The pair must reach that actual owner-level assembly. F388's approved cell plan preserves the exact indexed dispatcher for same-count/same-kind inputs, so its then-implemented aligned emitter is a genuine provider for F389's new explicitly qualified cell route. No donor stack or reviewed-only provider completion is adopted.

## Spec reference

- `docs/hld/14-development-backlog.md:10465`, F389/Q-S961-INT-141, M, regression, intake B04 B05 B06 B08 B09 B10 B14 B15 B16.
- `docs/hld/03-architecture.md`, actual physical source owners, operation-local authority and staged publication.
- `docs/hld/04-opc-and-packaging.md:2102`, preserved comparison source spans, QName/relationship custody and package-wide candidate postconditions, and :2494, checked Word source ownership.
- `docs/hld/10-bindings-spec.md:3118`, all-story revision inspection, :3256, resolution/all/author/date/id selection, :3276-3315, comparison diagnostics, options and left-biased ignored values.
- `docs/hld/12-testing-strategy.md`, source-qualified old/fixed regression, schema versus actual application proof, independent native provenance and installed consumer qualification.
- Approved sole `.claude/plans/F-X388-design.md`, retained-cell aligned emission, raw/root carrier and source gap admission, final-string leaf range assembly and bounded same-tc observer contract. Exact observed hash accompanies SOURCE-PINS.json.
- `.claude/plans/F-X348-design.md:23-36`, qualified relationship-id presence supersedes local-anchor reference semantics. Comparison does not acquire new copy/remap authority from that story.
- Frozen `.claude/scratch/S96.1-github-intake-20261117-1`, HANDOVER, ADDENDUM1 and MANIFEST2, issue-453-body.md case2 and PR454 verified-head comparison.rs:21735-21793. PR head b2d894224884a174cae7e7727aac6e3bd5bdd4e4, released base eb980e94c8ae1f8b42612f918482bc627e0141a0. Raw-media attempts are historical and not donor authority. No donor code was executed.

## Approach

### Restricted final-pair alignment

Extend existing replace_changed_paragraph_runs, preserving its complete-field close/grow behavior, FieldBalance::Uncarried rejection, accepted carried ranges and marker disjointness. On an entry not consumed by an existing accepted range, unpair ONLY a positively qualified final matched paragraph pair. A new private helper in comparison.rs owns this decision and its actual source witness:

```rust
struct TerminalHyperlinkPair {
    original: usize,
    edited: usize,
    sources: [String; 2],
    bindings: [NamespaceBindings; 2],
}

fn terminal_hyperlink_pair(
    position: usize, aligned: &Alignment,
    original: &[Option<&CT_P>], edited: &[Option<&CT_P>],
    original_signatures: &[String], edited_signatures: &[String],
    options: &ComparisonOptions, metadata: &Metadata<'_>,
) -> Result<Option<TerminalHyperlinkPair>>;
```

This operation-local record is the concrete admitted source witness, not a cache or second model. It retains the actual original/edited input indices, exact paragraph source strings and their actual parent NamespaceBindings from the active SourceSnapshots. Capture both while metadata is read-only, require the matching root/source records belong to those physical paragraph keys, then clone only these two admitted paragraph strings and bindings. No borrowed reference into source_frames survives any mutable emission or ID allocation. No whole cell/story snapshot is copied and no source read is skipped. Charge the real admitted source_fragment/namespace work to existing checked-work/resource observations, with no new allowance or claimed clone-free path. Missing source means no new admission, not guessed serializer authority. F389 extends the existing private replace_changed_paragraph_runs call with this actual metadata read and returns `(Alignment, CarriedParagraphs, Option<TerminalHyperlinkPair>)`. Its body/control and F388-derived cell callers consume that real record in the same operation. No speculative future hook is added to F388 before F389 implementation.

Require position+1 == aligned.len(), both indices resolve to paragraphs, signatures differ, paragraph_boundaries_differ is true, and one side has no hyperlinks while the other has one or more admitted hyperlinks. This covers gain/loss, not arbitrary target replacement, bookmark transition or all boundary changes. All existing option-aware signature/source validation remains in force. The new source eligibility uses actual snapshot owner keys on both sides and cannot be replaced by equal model counts or serialized text. A nonterminal pair and an ignored/no-effective-change pair retain its existing path. A link-empty or nested-invalid payload still reaches the existing whole-paragraph publisher's refusal rather than acquiring valid grammar from a Boolean predicate.

The pair must have unchanged bookmark/comment marker structure and satisfy existing cross-input disjointness against ALL containing-owner paragraph identities. Therefore a shared bookmark/name/comment range in the pair still refuses because replacing it twice would duplicate authority. Local link targets defined elsewhere are not themselves duplicated markers in this pair. Do not copy the donor's separate bookmarked-heading relaxation. Both paragraphs must be free of modeled Field payloads, complex Begin/End events and uncarried simple Field shells. Existing successful whole-field carry is handled by the original accepted-range mechanism, not reclassified into this new exception. Genuine paragraph raw/opaque boundary records, inline control boundary changes and unknown owner transforms remain outside this new domain.

Rewrite an admitted pair as `(Some(old), None)` followed by `(None, Some(new))`. Do not assign carried-field credit to this new pair. Keep refuse_uncarried_field_owners and ordinary held-owner checks afterward. No empty extra paragraph, dummy retained owner, wrapper-side mark surgery or resolver guard removal is used. For noneligible cases return None and preserve existing behavior. Source contradictions encountered by existing fallible checks retain their authoritative errors and package atomicity, never catch and retry.

Before returning the record, correlate both actual qualified p sources to their modeled physical runs and hyperlinks. Root-attribute carriers remain source-owned. Require no significant nonchild gap or unmodeled paragraph boundary record, and hyperlink child grammar restricted to the existing supported qualified run payload and whitespace. A foreign/opaque child or meaningful comment/PI/CDATA gap declines the new domain before emission, rather than disappearing through model serialization. Existing modeled/typed run source checks still validate every selected run and original unknown run attributes/children. No synthetic source is built to evade a failed correlation.

Whole-paragraph publication already restores each actual run through preserve_run_source at comparison.rs:18776, but its model-written hyperlink shell does not itself prove lexical attribute/prefix preservation. Add this private source-owning finalization, applied only to an output corresponding to an actual TerminalHyperlinkPair side:

`fn restore_terminal_hyperlink_shells(published: String, paragraph: &CT_P, source: &str, source_parent: &NamespaceBindings, destination_parent: &NamespaceBindings) -> Result<String>`

Correlate actual source qualified hyperlink spans and actual generated retained shells to the same modeled envelope order/count and run coverage, never text equality alone. For each shell parse exact source and generated opening/inner/closing spans in their actual namespace frames. Build that bounded shell from the exact source opening and close plus the actual generated tracked interior. Namespace-close generated direct child fragments using existing source_child/source_fragment and their actual generated parent frame before placing them under the source opening. Close only required inherited source root bindings on that same source opening when destination bindings differ, preserving authored attributes and lexical values. This is explicit source-slice composition, not a claim that restore_extracted_root restores attributes: that existing helper at :12715 only removes redundant closure declarations and can be used only for that limited cleanup. Verify the actual qualified relationship id/local anchor values agree with the current owner graph after any already-existing source-qualified graph reconciliation, never copy a stale source id into another owner graph. Preserve existing authoritative graph refusal if that exact custody cannot be established. Check qualified child source/coverage and QName/binding agreement, perform disjoint edits in reverse byte order, and refuse a contradiction atomically. The original side uses the original source/bindings and the inserted side its edited source/bindings. All stored sources are owned values in the local pair record, so finalization cannot read dangling snapshot borrows after Metadata changes. A shell's raw attributes and supported run children thus retain source authority rather than taking the canonical model spelling. If source and generated namespace obligations cannot both be carried without rebinding a retained QName/value, return the existing structured error rather than renaming opaque source or silently weakening admission. The paragraph shell, properties and tracked content remain owned by the existing publishers. The helper does real source restoration, not forwarding.

Body/control/cell assembly applies finalization to the just-emitted deleted/final inserted entry according to the record's actual input index. Existing previous-mark mutation afterward touches pPr only, so it does not invalidate the restored hyperlink shell. These whole-paragraph outputs append no leaf publications, as proved below. Do not modify ordinary inserted/deleted/final publishers globally or add a persistent metadata mode flag.

The admission helper does actual admission, not merely forwarding. No new module, file, public API, option, feature, trait, generic or cache is proposed. It uses the same actual marker inventory as replace_changed_paragraph_runs, factored locally if needed rather than maintaining divergent marker qualification.

### Actual zero-preceding and terminal mark sequence

Zero preceding means one physical paragraph in the relevant body, cell or block content container, not a malformed empty owner. Existing assembly suffices after unpairing:

1. At deletion, next_kept_owner(:14511) sees the following insertion because its left/right presence differs. Thus the old paragraph emits as a normal deleted paragraph through deleted_paragraph(:18705), with a selected deletion mark and tracked old content. No earlier paragraph is requested.
2. The final insertion has no next retained owner. mark_previous_paragraph(:14540) chooses the just-emitted deleted paragraph. It adds an insertion mark to THAT paragraph and returns the correct rejected PropertySide.
3. with_mark_revision(:24903) orders insertion before deletion and retains both, rather than overwriting the deletion marker. The old paragraph mark is removed on either relevant complete resolution, with the corresponding old/new content removed on its proper side.
4. final_paragraph(:14646) emits the inserted final paragraph with a retained terminator. final_paragraph_properties_xml(:18540) carries actual accepted/rejected paragraph and mark properties, retaining the final owner's section source under its current policy. Accept gives the edited paragraph and Reject the original paragraph without deleting the terminator.

One/many preceding paragraphs exercise the same sequence. They do not become the marked previous owner because the newly emitted deleted paragraph is adjacent. Body sectPr, cell final p and control content close remain real container boundaries. Tables, opaque trailing owners and held final owners keep their actual existing mark/refusal policy. No public selector semantics or revision IDs are changed. Ignore-formatting cases retain the actual existing whole-paragraph final writer policy: final_paragraph_properties_xml(:18549) returns the final owner's own XML when that option is true, rather than creating a new property revision. Compare/resolution baseline assertions must therefore use the stated existing ignored-formatting projection and independently record the actual retained raw property source. Do not falsely require complete original/edited raw pPr equality under an option that deliberately excludes those properties, and do not use that exclusion to weaken the no-ignore exact property tests. The documented original-side ignored Field cache remains a separate obligation.

For the minimal exact Call/Write fixture below, without pPr differences or opaque gaps, planned whole-source wrapper counts are five revisions: gain has two deletion revisions (old content and old paragraph mark) and three insertion revisions (old mark, new prefix content and hyperlink inner content). Loss reverses the content-wrapper count, giving three deletion and two insertion revisions. This follows tracked_paragraph_children at revision.rs:1191, which leaves the hyperlink shell outside the run revision and wraps its contents separately. It is a planned structural expectation, not an executed count. Same fixture counts apply to Run/Word/Character because this path publishes whole paragraphs. Additional property/mark differences have their own actual pPrChange/rPrChange records and must be asserted independently, never hidden in an aggregate five.

### Concrete physical cell consumer and provider composition

F389 owns extraction/reuse of the then-implemented F388 aligned cell emitter, in the existing comparison.rs. Do not add an unused F389 hook to F388 product implementation. The F389 private extraction has this contract:

```rust
fn compare_cell_aligned_from_xml(
    original: &CT_Tc, edited: &CT_Tc, location: &str,
    metadata: &mut Metadata<'_>,
    diagnostics: &mut Vec<ComparisonDiagnostic>, original_xml: &str,
    aligned: Alignment, carried: &CarriedParagraphs,
    terminal_pair: Option<&TerminalHyperlinkPair>,
) -> Result<String>;
```

The F389 terminal caller retains the actual owned `Option<TerminalHyperlinkPair>` returned by replace_changed_paragraph_runs and passes `terminal_pair.as_ref()` into this extracted emitter. Its Some value borrows only the local record's owned strings and bindings, not Metadata or a SourceSnapshots frame, for the duration of the call. Mutable Metadata emission can therefore allocate ids without invalidating or conflicting with that immutable witness. The unchanged F388 structural route passes None. These are two real current callers of the F389-owned extraction after provider integration, not a parameter/hook added to F388 for a future consumer.

Within the emitter, Some(pair) must correlate its original/edited input indices to exactly the admitted deletion and insertion entries of the supplied alignment, with complete matching source/binding custody and no duplicate consumption. Call restore_terminal_hyperlink_shells on each corresponding emitted paragraph using that side's stored actual source/bindings and actual generated destination frame. Finalize the deleted entry immediately after its whole-paragraph publication, then the final inserted entry after final_paragraph. The subsequent existing pPr mark mutation changes no hyperlink shell. Complete this source-shell finalization before concatenation, final prefix-sum leaf offsets, cell root restoration and proof publication. None performs no terminal source lookup/reconstruction and retains the existing F388 emitter work. An unexpected pair/index/source contradiction is an atomic error, never recomputed eligibility, a hidden metadata side channel or a post-assembly guess.

It owns the actual source/root/carrier/gap/anchor validation, final-string emission and proof remapping already required and implemented by F388. It validates complete index coverage/order, paragraph-only unmatched entries and paired nonparagraph anchors before publishing. It is not a generic trust-the-caller string emitter. Current indexed extra_xml/formatting/error behavior remains unchanged outside the explicit F389 terminal admission.

In compare_cell_from_xml, before the unchanged samecount/samekind indexed route, recognize only a final cell pair admitted by the same terminal source-qualified helper. Run the existing option-aware align/pair_gaps/replace_changed_paragraph_runs and source-qualified F388 admission, then pass the actual returned pair by optional borrow into the extracted aligned emitter. Do not pass None for an admitted F389 terminal route. Other new structural input remains F388's path. Noneligible same-count cases stay on the exact F388 indexed path with no catch/retry. Do not change compare_paragraph globally or duplicate the complete cell source framework. Typed controlled cells use their actual source-qualified owner, not a guessed row ordinal.

The new terminal route still requires F388's exact retained root carriers, absent genuine cell extras, supported source intervals, paired tables/controls, namespace closure, final legal cell p and checked proof bounds. Current cell root/tcPr, row/grid/span/omissions, other cells and nested tables remain unchanged. No row.cells mutation or F293/F375 classifier expansion occurs.

### Private projection with real preceding leaves

F388 owns a same-tc Accept/Ids text-leaf merge transport. F389 preserves that contract for cell projection. A distinct actual composition case exists for paired textbox body/block-control ends: revision.rs:2792 currently refuses any merge while ANY source leaf is observed, even when all leaves precede the merged pair. The real paired textbox projection calls the observer with Accept/Ids at comparison.rs:24298.

The whole-paragraph publishers use paragraph_children_xml with immutable &Metadata(:18744), so they cannot append LeafPublication entries. A terminal pair consequently carries no newly captured in-chain leaf proofs. Do not clear existing proofs to force that fact. Prove it from the real emitted packet in a discriminator with nonempty earlier leaves.

F389 adds only a bounded observer exception on the actual XmlTree, alongside the F388 cell helper:

```rust
fn observed_terminal_pair_without_leaves(
    &self, parent: usize, child_slot: usize, state: &RenderState<'_>,
) -> Option<[usize; 2]>;
```

Require Accept plus Ids, actual whole qualified t/delText observers under qualified runs, a contiguous terminal pair of semantic modeled qualified paragraphs under the SAME qualified body or proved block sdtContent, first paragraph carrying selected insertion AND deletion paragraph marks, and second paragraph retaining its selected terminator. A body's retained trailing sectPr may follow, but no table, third content owner or opaque trailing payload. No observed range may intersect either pair paragraph. A nonempty observer elsewhere is allowed and retained. Check all range/ancestry bounds without panic or new rendering side effects. None retains the original observer refusal at its original site.

For sdtContent, prove block grammar through the actual owning qualified sdt and its enclosing body/cell/related-story or already proved block-control context. The immediate paragraph owner is still the actual sdtContent. Inline/row/cell control payloads and opaque ancestry cannot become block solely from a local name or a distant tc. Reuse the existing XmlTree modeled/semantic/qualified grammar at revision.rs:3597 and actual inherited context. The two chain paragraphs must have at most one direct pPr, in first position. Interparagraph and paragraph-internal nonchild gaps must be ASCII whitespace only, matching the bounded source policy. Whole qualified leaf text is not itself a gap. Foreign QName lookalikes, meaningful comment/PI/CDATA gaps, crossed/retained tables, missing partner, Reject and all other scope modes, nontext publication roots or an in-chain observed leaf retain the old observer refusal.

Use the existing ordinary merged-paragraph renderer. This exception renders no observed child in the chain, so no new leaf update is introduced or shifted there. Earlier leaf ranges retain their normal existing parent/root shifts, later buffers are not fabricated, and the final chain has no later sibling proof to reposition. Preserve both RenderState constructors at revision.rs:608/:1076, existing ordinary empty-observer execution and the separate Reject-only property-replacement guard at :2588. Do not widen F388's tc helper or add a global observer switch. If actual source produces any in-chain leaves, refuse and return to independent design review for a concrete source-backed mechanism, not a test waiver.

### Hyperlink graph, source and ignored values

Require BOTH local w:anchor and reporter external qualified r:id forms. External graph facts are the actual owning story part's relationship id, hyperlink type, target and TargetMode, not a same-spelled main-document id. Keep existing graph staging, reconciliation and source attribute/child publication. Tests include the same rId spelling resolving to different targets in main/header/footer, actual namespace aliases, unknown link attributes and supported retained source child bytes. Missing/wrong-type/unsafe or incompatible graph edges retain the authoritative existing error and immediate-input atomicity. Do not infer a new hyperlink-placement validator or target normalization.

F348's rule is qualified relationship-id PRESENCE superseding local-anchor reference semantics. A qualified id plus w:anchor must not become a local bookmark rename merely because the anchor matches a definition. Empty/entity-spelled id or wrong graph still retains existing graph failure independently. A foreign/unqualified id does not suppress the active local Word anchor. Comparison does not copy bookmarks or implement F348, and needs no formal F348 dependency to preserve this contract.

Keep ignore_fields original-side cached NUMPAGES in an unaffected footer. Accepted comparison values are the existing field-excluded policy projection, not all edited raw bytes. An edited supported hyperlink outside the ignored Field must still change. No complex/simple Field retirement, instruction change, complete-field carry, field reads/budgets, held revision policy or unsupported opaque behavior is relaxed.

## Consumer map

| Rule | Actual calls and outputs | Shared policy/source | Lifecycle |
|---|---|---|---|
| Body and related stories | compare_body_impl, compare_story_inner_impl and actual story document projection -> replace_changed_paragraph_runs | Existing real owner order, relationship graph, held mark guard and section source | Compare, inspect pending XML/revisions, both resolutions, save/reopen and second compare |
| Block controls | compare_control_from_xml -> compare_control_content alignment and existing final assembly | Actual block context, sdtPr metadata/type/binding refusal, source gaps and control envelope | Same lifecycle, direct and nested |
| Physical cells | compare_row and typed control cell -> compare_cell_from_xml -> F389 extraction of implemented F388 aligned emitter, Some(actual borrowed pair) for F389 and None for existing F388 structure | Actual per-entry original/edited source-shell finalization before final assembly/proof/root shifts, exact carriers/gaps/anchors, leaf buffers and final p | Same lifecycle, neighboring cell and nested table assertions |
| Paired textbox | Existing actual VML/DrawingML host projection, real Accept/Ids leaf observer | Qualified wrapper body/block-control only new no-in-chain-leaf exception, F388 tc path unchanged | Actual preceding source leaves, wrapped/resolved maps and retained metadata |
| Native public | Document::compare / compare_with_options -> Result<Vec<ComparisonDiagnostic>>, story_revisions -> owned snapshots, accept/reject all/selectors -> Result<usize> | Existing Run default, option validation, RFC3339 time, staged package atomicity | All pending/resolved/reopened/second-comparison observations |
| Python | Existing Document.compare keyword surface, revisions tuple, accept_all/reject_all and author/date/id methods | Same effective options, installed artifact, Conservative changed-package publication and held handles | Same source package, both destinations, actual tuple and second public compare |
| CLI | Existing compare, revision list and accept/reject commands | Existing option parser, graph/selector and output policy, no flag addition | Actual command output packages inspected by Native/Python |

No public API, numeric field, unit, None/empty conversion, model collection lifetime or new binding stub is introduced. Native retains `compare(&mut self, edited: &Document, author: &str, timestamp: &str) -> Result<Vec<ComparisonDiagnostic>>` and `compare_with_options(&mut self, edited: &Document, author: &str, timestamp: &str, options: &ComparisonOptions) -> Result<Vec<ComparisonDiagnostic>>`. Native accept_all/reject_all take no public argument and return Result<usize>, and story_revisions returns the actual owned all-story snapshot collection. Python retains `compare(edited: Document, author: str, timestamp: str, *, granularity="run", ignore_formatting=False, ignore_whitespace=False, ignore_fields=False, ignore_comments=False, ignored_stories=None) -> tuple[ComparisonDiagnostic, ...]`, `revisions -> tuple[Revision, ...]`, `accept_all() -> int` and `reject_all() -> int`. Its author/date/id selector methods and existing keyword/bound conversions remain unchanged. None and [] for ignored_stories retain existing policy. Invalid required arguments retain existing conversion errors. Existing installed handle behavior is asserted on success/refusal, not inferred from reopen. No native/source-generated package counts as independent Word provenance.

## Behavior contracts and evidence

| Placement/state | Exact promise | Primary source | Planned proof |
|---|---|---|---|
| Final plain/link pair | New whole-owner deletion then insertion only on qualified gain/loss | comparison.rs:15113/:22552, donor verified-head :21735 | A1/A2 |
| Zero preceding | Mark just-emitted old deletion, keep inserted final terminator, ins before del | :14511/:14540/:24903/:14646 | A2 literal XML and both destinations |
| Cell p/tcPr/root | F388 source-validated emitter, new explicit dispatch only | Approved F388 sole contract and :19392 | A3 genuine provider LOCAL gate |
| Body/section/control | Existing PropertySide, pPr/rPr and final section source | :18540/:12590/:19746 | A4 exact formatting/section values |
| Observer outside pair | Nonempty earlier real leaves preserved, pair has no captured leaves, restricted source proof | :18744/:24298, revision.rs:2792 | A5 actual qualified projection |
| Link/graph | Actual local versus owner-part relationship authority and source bytes | F348 qualified id contract, existing source graph | A6 same id/different graph controls |
| Fields/raw/held | Current guarded refusal or admitted carry retained, no broad donor relaxation | :22552/:22718/:12277 | A7/A8 |
| Public repeats | Subsequent comparison separate from repeated resolution, all-story actual count | HLD10:3118/:3256, intake B15 | A9/A10 |

## Dependency readiness

F388 is implemented and integrated at9d6c70db with genuine LOCAL checkpointb43cdc9695aedf701938f2e7bb0c13fdc4a1df72. Both are ancestors of recorded F389 claimBase6f72c740ac5de9fa6714120cdcdc3d75c60e660f. Its source-qualified emitter and retained leaf mappings were consumed before implementation. Provider plan approval was not used as completion. The following requirements describe the approved provider contract and remain binding, with final acceptance debt distinct from the actually passed local prefix.

Required F388 LOCAL gate: implement ALL five named provider HLD impact files before local scoped verification, structured preparation and the integrated dependency-prefix checkpoint. The exact files are docs/hld/03-architecture.md, 04-opc-and-packaging.md, 10-bindings-spec.md, 12-testing-strategy.md and 14-development-backlog.md. Retain all original F388 local obligations, including actual source-qualified local A1-A9 native cases, including its D01-D07/X/R structural destinations, exact legacy/error route, correct lower root carrier classification, significant-gap/raw/anchor/field refusals with package atomicity, real nonempty L0/L01/L02 cell leaf mappings and restricted observer bounds, both pending/resolved save/reopen and actual subsequent comparison emptiness. Meaningful provider mutants, independent microscope 0 defects/0 smells/0 nitpicks and F388-bound scoped verification must pass. A structured prepared handoff must retain source/build/actual wait receipts and all final debt, and its integrated source must be an ancestor of F389's claimed Base. Root may use only an approved genuine LOCAL dependency-prefix checkpoint under WORKFLOW, not plan approval or oracle-only future promises.

The actual provider HLD impact is local work and is not deferred. Final F388 publish/native/installed/schema/hash/resource/seven-sample/Word16.115 qualification and final AS_BUILT/SPRINT_TRACKER completion ledgers remain due under the unchanged sprint union. A local prefix does not discharge or prematurely write those ledgers. A provider LOCAL completion must not delete F389/F390 cross-story 13-pair debt. F293/F375 row/cell-vector rules and F348 anchor semantics are preserved without a fabricated completed dependency. This historical design boundary supplied no provider implementation or started consumer. The current implemented provider and claimed consumer are recorded above.

## Approved genuine LOCAL provider gate for F390

INT adopted this exact reviewed LOCAL mechanism after independent bounded review f8598475, with 0 defects, 0 smells and 0 nitpicks. The original approved F389 contract and F389-to-F388 dependency remain. The genuine F390-to-F389 edge is registered only after this provider contract adoption. No implementation, completed provider capability, Source grant or global draft-gate exception is supplied. Actual provider completion still precedes consumer implementation.

This amendment adds NO F390-specific product callback, field, parameter, public API or unused source hook. F389 implements only its existing approved source-validating cell extraction, actual terminal witness and bounded terminal observer mechanism. F390 owns its later actual consumer extension, heading source records and nonterminal observer work after consuming the completed provider. There is no donor-stack shortcut or new whole-cell framework.

A genuine WORKFLOW dependency-prefix checkpoint requires ALL original F389 local obligations, without narrowing A1-A11, T1-T12 or their original Native/source/test contracts:

1. Before any F389 implementation claim, consume the actually implemented, locally verified and integrated F388 provider under its already approved genuine LOCAL contract. Recheck its exact source, real structural emitter/leaf maps and ancestor applicability, complete HLD-before-scoped/handoff evidence and all retained final debt. F388 plan approval alone cannot supply this precondition. The global draft gate remains independently binding. A F389 checkpoint cannot retroactively authorize an implementation that skipped its actual provider.
2. Execute actual source-qualified Native A1-A4 gain/loss and terminal cases. Preserve literal D08-D11 construction and both donor modes, missing body/control loss directions, exact reporter R03/R04 original external-link packages plus their inverses, and zero/one/many preceding paragraphs across body, cell, block-control and admitted related-story contexts. Assert actual pending owner order, ins-before-del old mark, real retained final p, actual revision membership/counts and independently correct accepted/rejected destinations. Minimal-five and separate property-change discriminators remain concrete, not observations inferred from diagnostics. Preserve body section, paragraph/mark properties, root/tcPr/grid/neighbors and nested-owner source.
3. Prove the ACTUAL F389 cell handoff under A3/A6: Some of the owned TerminalHyperlinkPair goes by optional borrow to the implemented extracted emitter, while existing F388 structure passes None. Actual original-versus-edited source/bindings must restore the corresponding emitted hyperlink shells before final concatenation, leaf offsets, cell root restoration and proof publication. Include the required cell qualified alias, unknown attribute lexical spelling, external relationship and both directions, with exact current owner target/type/mode. No stale SourceSnapshots borrow, side channel, opposite-side source or post-assembly source guess qualifies.
4. Execute A5 through the REAL paired VML and DrawingML consumers separately, with actual NONEMPTY preceding source leaves and no observed leaf intersecting the terminal two-p pair. Prove actual Accept/Ids merge, original source occurrence/mapped slices and no temporary revision leak. Keep the in-chain leaf, wrong inherited control grammar, meaningful raw/gap, table/missing partner, nontext root, Reject and other-scope refusal controls. Preserve the actual F388 same-tc helper, ordinary empty-observer output and separate property-replacement guard. Zero/unreached observer setup or cleared proof is not a passing discriminator.
5. Execute remaining Native A6-A8 source/graph/Field/marker/held/error obligations and A11 options. Local anchors and external r:id retain actual owner-specific graph and qualified-id presence policy, including related-part same-id/different-target, aliases/id+anchor, unknown source and authoritative graph/source errors. Complete carried Field successes and simple/complex/uncarried/shared-marker/raw/opaque/held refusals retain their first Result and immediate original/edited/held package atomicity. Default and explicit Run, Word, Character, each relevant ignore and reporter combination retain current source/action policy. Ignored original NUMPAGES/cache and Field/read/resource budgets remain independent of supported link success.
6. Execute Native A9/A10 lifecycle and selectors on identified inputs. Save/reopen pending output before both independent Accept and Reject operations, then save/reopen each resolved destination. Perform actual subsequent compare_with_options against its respective independently asserted original/edited POLICY baseline with the same effective options and inspect actual story_revisions emptiness. Assert literal per-owner/relationship/raw/property package values separately. Preserve ignored original/opaque authority. Repeat resolution, diagnostic emptiness, or a self-correlated writer round trip is not a substitute. Keep all/author/date/id, unrelated held and partial-content/mark success/refusal counts and actual remaining revision membership. All original other local checks remain required even when not repeated in this gate list.
7. Retain actual source-qualified old-source RED/ordinary characterization and repaired GREEN, with identified source/artifact/configuration, actual raw receipts and safe process waits. Complete every original meaningful compiled mutant, including restoring the final matched pair, marking the inserted terminator, overwriting the old del mark, omitting zero-prefix handling, main-part graph substitution, None/opposite cell witness, dropped Field/raw guard, cleared leaves and enabled observer Reject. A setup/compiler/early-admission failure is not a semantic mutant kill. Restore the exact candidate after each meaningful mutation and retain applicable evidence.
8. Implement ALL FIVE F389 HLD impact files BEFORE local scoped verification, structured preparation and the integrated dependency-prefix checkpoint: docs/hld/03-architecture.md, docs/hld/04-opc-and-packaging.md, docs/hld/10-bindings-spec.md, docs/hld/12-testing-strategy.md and docs/hld/14-development-backlog.md. Their current intent must match the actual implemented provider source/witness/observer/public policy. This is local spec work, never final oracle debt. Complete independent microscope passes until 0 defects, 0 smells and 0 nitpicks, with the current implementation and HLD diff assessed.
9. Pass the original exact /verify --scoped F-X389 floor and all applicable local metadata checks without weakening existing gates or replaying final suites per worker. Prepare with /complete-feature --prepare and validate the structured handoff, retaining actual source/build/wait identities, local A1-A11 evidence, mutants, clean independent review, implemented HLD list and ALL named final debt. Root integrates through the canonical workflow and records actual source ancestry. That integrated implemented F389 source must be an ancestor of F390's claimed Base, with transitive F388 applicability retained. Only an approved genuine LOCAL gate actually passed can support the workflow prefix state transition. No source review, plan approval or oracle-only future promise can mark provider Done.

All original final debt remains explicit and mandatory: installed Python3.9/3.12 and actual CLI/typing/stubtest, complete thirteen-pair union after F390 readiness, actual independent native/schema/Word16.115, final-source F286 NativeAll/PythonAll/RSS/timing and every original numerical/resource/Field budget, immutable49hashes/seven samples, applicable WASM, publish dry-run/.crate size/rustdoc, three-host SemVer/F321, the permitted final hosted CI action, /verify --full and /sprint-review. This local gate does not replace any required public or external qualification. Final AS_BUILT/SPRINT_TRACKER and final plan completion ledgers wait for actual final acceptance and are written once by INT. The LOCAL exception changes that final ledger timing only. It does not defer HLD, admit new source/resource authority, re-record baselines, authorize Target sharing/cleanup or create push/tag/release permission. Root's formal dependency registration, actual status/policy checks and any eventual source/runtime grants remain separate authorized actions.

## Acceptance criteria

| ID | Exact input/setup | Expected observation/refusal | Consumers | Local test | Final debt |
|---|---|---|---|---|---|
| A1 | D08-D11 exact donor inputs, all four gain/loss placements after adding missing body/control inverse cases | Separate pending XML, actual revision kinds/counts and literal destinations, hyperlink shell remains outside run revisions | Native body/cell/control | terminal_link_donor_pairs | All13 final union |
| A2 | Zero/one/many preceding paragraphs, gain/loss, both link forms | Terminal pair is two emitted owners, old mark has ordered ins+del, new terminator retained, minimal exact fixture count5 with direction-specific kinds | Native and public representative cases | terminal_link_zero_and_preceding | Installed/CLI/schema/Word |
| A3 | Samecount/samekind final cell, preceding table/control and unrelated cell | Only new qualifying domain uses implemented F388 emitter with Some(actual pair), source-qualified alias/unknown-attribute/external-id shells restored before assembly, existing F388 None unchanged, cell root/grid/tcPr/other cells unchanged, legal final p | Direct/nested/typed-controlled cell | terminal_link_cell_provider | Provider LOCAL edge/qualification |
| A4 | Distinct pPr, mark rPr, body section and original unknown property source | Both destinations retain exact intended property values and raw authority, extra property revision kinds asserted | Body/cell/control/related stories | terminal_link_final_properties | Native Word final qualification |
| A5 | Real paired textbox, preceding changed p with nonempty x:unknown leaves, terminal body/block-control gain/loss and cell control | Real observer reached with earlier ranges and no in-chain leaves, maps/source metadata exact, normal cells use F388 proof, all refused bounds retained | VML and DrawingML separately | terminal_link_projection_leaves | Real installed/native-host inputs |
| A6 | Local anchor and exact reporter rIdLink, alias bindings, id+anchor, same id/different owner graph | Target/type/mode and lexical attributes/children preserved at actual owner, foreign-id/local positive and original graph errors retained | Main/header/footer/comment/note/story placements admitted today | terminal_link_owned_graphs | Actual schema/Word/installed graphs |
| A7 | Shared bookmark/name/comment range, unmatched/opaque markers, Field Begin/End/simple shell, raw cell | Existing duplicate prevention, Field/raw guards and complete carried positive controls unchanged, no source loss | Every new publisher | terminal_link_field_and_marker_bounds | Existing owner corpus |
| A8 | Held final or earlier marked owner, missing partner/table/opaque trailer, independent later error | Correct existing refusal/first Result and complete original/edited package/held state unchanged | Native/Python/CLI | terminal_link_atomic_refusals | Source/resource final qualification |
| A9 | Each resolved output saved/reopened then compared to respective policy baseline | Actual second compare adds ZERO all-story revisions, literal per-owner package projection correct, diagnostic vector inspected separately | Native/Python/CLI | terminal_link_second_compare | Same source/artifact identity |
| A10 | Repeated all/author/date/id resolution and unrelated held revision selection | Existing counts/selection/atomicity and actual remaining revisions, repeat resolve separate from A9 | Native snapshots, Python revisions, CLI list | terminal_link_resolution_selection | Installed public matrix |
| A11 | Default/explicit Run, Word, Character, each relevant ignore and reporter combination | Whole-pair structure/count fixed for exact minimal fixture, ignored NUMPAGES retains original cache and owner, existing unaffected routing stable | All public compare consumers | terminal_link_option_policy | Final public suites |
| A12 | Integrated source | 49 unchanged baselines, seven samples, native/schema/installed/resource/SemVer/full gates | Final source/artifacts | Local gate does not discharge | Word16.115/F286/full verify/review/CI |


For A9, perform the operations explicitly. Let accepted and rejected be independent reopened copies of the same pending output. Resolve accepted with accept_all and rejected with reject_all, save each and reopen. Call Native compare_with_options on accepted against the independently prepared edited-side policy baseline and on rejected against the original-side policy baseline, using the same effective options, then inspect story_revisions().is_empty() on each. The edited-side policy baseline keeps original ignored Fields/caches and excludes ignored formatting/whitespace only under the existing policy, with named literal values independently asserted. Installed Python invokes compare with those same keyword options and asserts revisions == (), not compare's diagnostic tuple emptiness. CLI runs compare on each resolved package/baseline, saves its output, and actual revision list must be empty on that output with Native/Python reread agreement. Repeating accept_all/reject_all on a resolved package is an additional zero-count/idempotence check, never a substitute for these two subsequent comparison calls.

B04 maps A1-A4. B05 maps A6. B06 maps A1/A2/A8. B08/B09/B10 map A7/A8. B14 maps A11. B15 maps A9 and actual pending/resolved revision observations independently of diagnostics. B16 maps A10/A11 and the actual installed/CLI routes.

### Exact donor and reporter cases

Retain D08: in_cell([P("Call the desk.")]) -> in_cell([linked("Write to ","the desk")]), D09 exact inverse. D10: [P("Lead."),P("Call the desk.")] -> [P("Lead."),linked("Write to ","the desk")]. D11: control([P("One."),P("Call the desk.")]) -> control([P("One."),linked("Write to ","the desk")]). Definitions are the literal retained verified donor function: P uses xml:space=preserve, linked uses w:anchor="target", control is around-wrapped sdt/sdtContent and in_cell includes Lead./Tail. plus the unchanged second cell x. Retain their exact construction and both original donor modes, default Run and Word+ignore_fields+ignore_formatting. Add body/control LOSS as distinct cases, not a claim the donor already included them.

R03 is the exact issue453case2 one-paragraph cell gain: around a two-cell table whose first cell is P("Name") and second P("Call the desk.") -> second P(t("Write to "), external link("the desk")). R04 is the exact issue453case2 body gain after P("Lead."). Use the original helper/package, external rIdLink relationship to https://example.com/, hyperlink type, External mode, tcW/grid3000 and original sectPr. Preserve exact bytes/source identity in test construction. Add exact inverses as R03L/R04L and block-control versions using that same external relationship, then zero/two-preceding variants. The local donor link is not a substitute for this reporter graph. Private unreduced documents are unavailable and not requested, historical released failures remain attributed only.

F388 owns D01-D07 and F390 owns D12-D13. The final complete thirteen-pair union retains every input separately. F389 does not claim the other owners passed, silently remove their inputs or require their unfinished implementation as an invented local gate. If an actual mandatory F389 case crosses their unapproved scope, return to INT with the concrete dependency fact before approval/completion.

## Test matrix

| Case | Combined state/options | Literal assertion | Wrong implementation rejected |
|---|---|---|---|
| T1 | D08-D11 plus body/control loss | Exact two-owner pending source and complete both destinations | Repair cell only or donor gain only |
| T2 | Body/cell/block-control, zero/one/two preceding, gain/loss, local/external | Old ins-before-del mark and retained new terminator, count5 for exact no-pPr fixture | Dummy paragraph, earlier-owner mark or global guard removal |
| T3 | Original left jc/mark-bold, edited right jc/mark-italic | Existing final property writer emits exactly one pPrChange and one rPrChange in addition to minimal5, both literal resolved formatting values | Lost mark/pPr or edited-only properties on Reject |
| T4 | Cell plus related header/footer with same rId pointing to distinct External targets, qualified aliases/id+anchor | Own graph and exact source, no local remap of qualified-id anchor | Main-part graph or prefix-string qualification |
| T5 | Footer NUMPAGES original3/edited4, ignore_fields True with new link elsewhere | Original cached3/Field owner on accepted side, changed supported link present | Whole edited raw equality or Field dropped to pass |
| T6 | Root/cell extras, meaningful interior gaps, empty/nested link, table/opaque last owner | Current refusal or source-exact legacy behavior, complete package atomicity | Opaque drop, dummy terminator or broad donor Uncarried relaxation |
| T7 | Shared marker id/name/comment anywhere across input containers, disjoint target elsewhere | Duplicating case refuses, local target remains valid | Direct-pair-only inventory or blanket marker rejection |
| T8 | Real earlier source leaves in VML and DrawingML textbox plus final body/control pair | Observer input nonempty, ZERO leaf intersection with two merged paragraphs, exact earlier mapped slices and source attrs | Clears proofs or claims empty observer proves transport |
| T9 | Observer Reject/other scopes/nontext roots, in-chain leaf, wrong inherited control grammar | Original refusal at original guard, ordinary no-observer output unchanged | Blanket observer enabling or name-only block admission |
| T10 | Selected author/date/all, unrelated id/content selector and partial boundary selector control | Existing success/refusal and remaining snapshot counts, no synthesized shared IDs | Resolves unrelated revisions or assumes any one id selects whole5 |
| T11 | Both resolutions saved/reopened, compare again to corresponding policy baseline | Actual second-compare story_revisions empty and literal destination agreement | Repeat resolve/diagnostics used as B15 proof |
| T12 | Native inputs -> installed Python / CLI -> Native reread, default and all explicit granularities | Same effective policy and actual all-story result, existing handles/errors | Native-only proof of public options/bindings |

T3/T4 include a samecount/samekind cell terminal gain and its loss inverse with an actual qualified alias such as q:hyperlink, an unknown attribute whose authored single quotes/entity spelling differ from model serialization, and the reporter external relationship graph. Assert the exact side-owned QName/attribute lexical source and required namespace closure in the emitted shell, with actual graph target/type/mode and both resolved destinations. A relevant semantic mutant passes None instead of the admitted Some(pair) into the cell emitter, or chooses the opposite pair source, and must fail this discriminator for source custody rather than setup. A paired ordinary F388 structural case passes None and preserves all existing source/proof output. No source loss is claimed before execution.

Risk-based coverage is bounded, not a Cartesian test suite. Every required placement/direction/link form and zero/one/many prefix appears explicitly. Native exercises detailed source/refusal/selection combinations, installed Python/CLI exercise actual reporter inputs and representative cell/control/related cases with each granularity. Source aliases/unknown attrs and held failures are distinct from runtime application evidence. No unrelated effective-style engine, collection getter or numeric conversion is introduced.

## Test plan

| Timing | Category | Test | Observation |
|---|---|---|---|
| Local before edits | regression/characterization | terminal_link_* old-source cases | Actual identified-source failure or existing behavior, true reached cause, no invented RED |
| Local fixed source | regression/round-trip | A1-A11 and T1-T12 in existing carriers | Literal XML/model/graph, pending and resolved save/reopen, exact revisions and second comparison |
| Local fixed source | source and mutant | Restore paired final entry, mark inserted final, overwrite old del marker, skip zero-prefix, graph from main, pass None or opposite witness to the F389 cell emitter, drop raw/field guard, clear preceding leaves, enable observer Reject | Each relevant discriminator fails for its own actual semantic cause |
| Provider prefix | workflow | Reviewed F388 LOCAL gate and integrated prepared source | Real provider evidence and source ancestor, final debt retained |
| Local completion | workflow | Independent microscope and /verify --scoped F-X389 | Repeat to 0 defects/0 smells/0 nitpicks, approved contract/HLD/handoff checks |
| Final integrated | public | Source-qualified installed Python3.9/3.12, actual CLI, typing/stubtest and all13 union | Actual public values/options/graphs/revisions, no blanket Native proxy |
| Final integrated | native/schema | Actual Word16.115 session and applicable schema/native producer gates | Real open/save/resolve/reopen and lawful final marks, no synthetic parity claim |
| Final integrated | union | /verify --full, 49 unchanged hash entries/seven samples, applicable WASM/publish/rustdoc, F286 NativeAll/PythonAll/RSS/timing, three-host SemVer/F321 and /sprint-review | Once on identified final source/artifacts, original thresholds and provenance retained |

The test gate is **regression**. No test, build, candidate, controller or runtime probe ran in this preparation. Future implementation uses existing integration/libtest carriers, pinned Rust1.97.1 with --locked --offline --jobs 2 and RUST_MIN_STACK=8388608, an exclusive target for its claimed tree, real process wait receipts and separate metadata/product failures. No new binary fixture/test binary, baseline re-record, whole-suite/oracle per-worker run, publication/tag or new push is authorized. INT retains the sole final hosted-CI push/dispatch gate.

## HLD impact

- `docs/hld/03-architecture.md`
- `docs/hld/04-opc-and-packaging.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`
- `docs/hld/14-development-backlog.md`

## Risk routing

| Matched row | Added checks in final union |
|---|---|
| Parser/serializer | HLD04/06 sequence, unknown XML/namespace retention and actual round-trip controls, no new grammar from local names |
| XML relocation/multiple parents | Body/cell/block-control/related owners, final p and property sequence, typed control inheritance and invalid placements |
| Shared semantics/compatibility/order | Same inputs/actual graphs across Native/Python/CLI, direct/default/selected and zero/one/many cases |
| Grammar/scope/empty state | Zero preceding is real sole p, no malformed empty-cell repair, unsupported selector/opaque/context atomicity |
| Contributed PR/new issue | Pin verified source/reporter helper, all B rows/D08-D11 plus missing inverses, retain whole13 debt |
| Cached projections | Actual source leaf owner/range preservation and refused unproved domain, both held/fresh lifecycle observations |
| Public behavior/PyO3 consumer | No new signature, intentional formerly refused support disclosed in three-host SemVer, installed typing/stubtest, applicable WASM and package dry-run/size rider |
| External oracle | Pin actual Word16.115 and native-produced source/output provenance, schema/internal success does not qualify it |
| Completion/evidence | Root-only dependency/status and affected policy suite after changes, independent provider/consumer review and actual source applicability |

No font/layout algorithm, unit conversion, new feature/trait/generic/module/file, cache or new performance threshold is proposed. Final F286 and all existing comparison resource/Field budgets remain unchanged and mandatory. Local diagnostics or named visits cannot replace those gates.

## Hash harness

Expected unchanged for all49 existing entries. This new domain repairs formerly refused final hyperlink boundary comparisons. Do not re-record a baseline. An unexplained existing-output delta blocks completion and is registered/reviewed separately. Seven samples remain mandatory final qualification.

## Implementation checklist

- [x] Independent F388 LOCAL-gate amendment adopted, actual provider prefix completed and genuine edge consumed before claim.
- [x] Actual independent full contract pass2 is clean and INT design approval is recorded.
- [x] Consume actually completed/integrated F388 provider with exact source applicability before implementation.
- [x] Freeze old-source actual results and literal pending/source/graph/property expectations.
- [x] Add restricted final-pair admission without broad donor/Field/marker relaxations.
- [x] Reuse then-implemented F388 cell emitter through F389-owned extraction, actual optional borrowed pair handoff and per-entry shell finalization before assembly/proof/root publication.
- [x] Prove zero-prefix mark sequence, all directions/placements/forms and exact revision membership.
- [x] Implement only the bounded no-in-chain-leaf body/block observer exception, retain all ordinary/Reject/raw guards.
- [x] Run meaningful local GREEN/mutants and independent microscope/scoped gates, update exact HLD list.
- [x] Preserve all13/provider/native/public/resource/harness final debts through prepare/integrate.
- [ ] Final integrated installed Python3.9/3.12, CLI, typing/stubs, all13 union, schema and Word16.115 acceptance.
- [ ] Final integrated hash49/seven samples, WASM, package/rustdoc, F286 NativeAll/PythonAll/RSS/timing, three-host SemVer/F321, hosted CI, /verify --full and /sprint-review.
- [x] Root integration and actual integrated LOCAL dependency-prefix recording before F390 claim.

## Open questions

Q-S961-INT-196 is registered by Root for the source-supported body/block-control observer composition gap, not an executed runtime defect. Its adopted direction is the narrow no-in-chain-leaf terminal pattern above, with all ordinary, Reject and nonmatching guards retained. The actual shared records retain that adopted narrow direction, and Root alone owns their updates.

Q-S961-INT-198 adopts the explicit actual optional borrowed cell pair handoff, with existing F388 None unchanged and per-entry source restoration before assembly/proof/root shifts. Q-S961-INT-199 requires all five provider HLD updates before local scoped/prepared/integrated-prefix evidence. Root registered both at metadata commit3c83112e after independent full pass1. Actual independent full pass2 closes their contract remediation with zero defects, smells and nitpicks.

No new user product question is required under standing INT adoption rulings. The selected mechanism and missing test directions are concrete engineering recommendations. The provider-contract approval blocker is closed by actual independent review, INT adoption and formal F389-to-F388 registration. The actually integrated F388 LOCAL provider was consumed before claim. F389 current source typing, local runtime controls and scoped checks now pass as recorded below. Approval itself never supplied provider completion. Final public/native outcomes remain unperformed. Any actual unsupported mandatory case or source contradiction returns to INT as a registered finding, not a waived test or broader implicit mechanism.


## INT approval

Approved under the standing adopt-INT-recommendation ruling after actual independent full pass2 report17570a5dd44c1c73b2dae16acc29b979a82e1fdcaf249e1392ea84056f0268fc, assessed draftc16018e022d27ed59a576417fee4d1d8d239ecc8f99149b53902b12580e6958f. The same actual reviewer separately returned0defects,0smells,0nitpicks for private F388 LOCAL proposal610141bd against approved base2979cede. INT read the entire F389 contract, the new provider gate and completed report, then adopted the provider contract before this dependent approval. Q198/Q199 are closed as contracts. No Source application, product implementation, LOCAL completion, runtime/native result or final qualification is inferred. At that historical approval epoch the story was unclaimed and blocked by actual F388 completion and the then-applicable global draft gate. Current implementation readiness is recorded separately below.


## Current integrated provider readiness, 2026-11-25

This current readiness checkpoint supersedes the historical unclaimed-provider and global-draft-barrier statements above without altering their recorded approvals or the approved A1-A12, T1-T12 and genuine LOCAL obligations. F388 is implemented and integrated at 9d6c70db. Its genuine LOCAL dependency-prefix checkpoint b43cdc9695aedf701938f2e7bb0c13fdc4a1df72 records completed provider state and done execution rows, with its plan approved and all final acceptance debt retained. Both commits are ancestors of the current canonical sprint HEAD before F389 claim.

Current canonical source independently matches the integrated provider: comparison.rs SHA256 66fb066028b06d4ef401822bc1fdca644da251638745820f1a6978d7fe859d71, revision.rs c8d9229b0d876aba0f57f8d3fcdd122b1685280d9321b668c460561b0c4f22f4 and lower table.rs 0c7e928deccbdf3b3bc32ed8c5f8a418d254a07d5a5538fabbd075360bd94409. Independent F388 microscope pass2 is clean at 2498d46d075319a4232d2538aea3d197977f9403bfb52d6f43d68dc7b402a210. The integrated provider includes all five HLD impacts, qualified native structural and real leaf-transport cases, thirteen meaningful compiled mutation outcomes, actual finite indexed old/fixed byte/error equality and successful scoped verification. These are provider evidence, not F389 runtime outcomes or final sprint acceptance.

The current concrete provider is cell_paragraph_alignment plus compare_aligned_cell, with replace_changed_paragraph_runs returning Alignment and CarriedParagraphs through body, cell preflight and block-control callers. F389 owns the already approved extraction and owned optional terminal-pair witness extension. Preserve the current indexed dispatch and preflight error ownership, Q885 actual deleted-arm/allocated-ID publication and F388 same-tc observer. Whole-paragraph publication still uses immutable Metadata and supplies no new in-chain leaf record. Actual nonempty preceding-leaf VML and DrawingML consumer evidence remains mandatory F389 work.

Under WORKFLOW's S96.1 approved-story ruling, approved F389 with its genuinely completed provider may now be claimed while unrelated plans remain draft. Its existing native libtest carriers are comparison.rs and revision.rs only. regression_test.rs belongs to concurrent F349 and is excluded from F389 source ownership. F389 owns those two implementation/test files and the five listed HLD comparison sections, with one sequential compiler lane and a unique tree target. No public API, scope, test obligation or final rider is redesigned. F390 and the complete thirteen-pair union, installed consumers, Word16.115, schema, immutable49/seven samples, F286, hosted CI, SemVer/version and final verification/review remain pending.

## Q-S961-INT-916, place the terminal baseline in its actual test module

Register under S96.1 F-X389 from the actual first baseline compile failure at worker crates/rdocx/src/comparison.rs:39682 and :39746. The new test was nested inside the final ordinary function, so its private cell_alignment_document helper is out of scope and libtest cannot name the inner item. Cargo check passed, but the libtest compile returned101 with three E0425 errors and one inner-item warning. No test body, fixture or semantic RED ran.

INT adopts moving the identical complete test body into the existing comparison::tests module beside its actual helper. Preserve all72 inputs, assertions, output names and loop order. Prove the whole product beforeimage and test bytes unchanged, retain the failed epoch, then run the corrected exact catalogue and baseline body through current Cargo. No helper visibility change, duplicate factory, parser/product repair or new file. Reuse the unaffected production check only with exact source correspondence. NextQ917, with Q915 reserved for the independently assessed F349 admission finding.

## Q-S961-INT-919, use the current XML attribute decoder

Register under S96.1 F-X389 from its first repaired library check warning at comparison.rs:23853. The new terminal hyperlink graph check uses deprecated decode_and_unescape_value. INT adopts the repository's existing decoded_and_normalized_value(XmlVersion::Implicit1_0, reader.decoder()) policy, matching qualified parser attribute values while preserving actual source-shell bytes, current graph checks and error placement. No lint suppression, public API or root/payload rewrite. Qualify actual alias/entity/lexical source controls under the existing plan.

## Q-S961-INT-920, preserve the two existing cell-test argument separators

Register under S96.1 F-X389 from actual repaired libtest compile errors at comparison.rs:37678-37679 and :37773-37774. Adapting two existing pure-cell qualification calls added None without the preceding comma. The library check passed, but no test catalogue/body ran. INT adopts only the two missing argument commas and pinned formatting, keeping every fixture and assertion and the actual read-only None caller. Retain the failed epoch, freeze the bounded correction and retry the exact current baseline batch after source correspondence. Q919 is the separate decoder correction. Next unusedQ921.

## Q-S961-INT-921, distinguish authored hyperlink shells from extraction closure

Register under S96.1 F-X389 from the actual existing postcondition diagnostics and new compositor at comparison.rs:23878. Root authenticated the154-member diagnostics packet85652414 and joined all12 representative gain/loss body/cell/control local/external guard values to actual raw lines. Actual hyperlink extra_attributes contain synthetic xmlns:w and external xmlns:r absent from wanted input models. source_child closes extracted fragments, and the new compositor copied that generated opening as though authored. This is a source-shell publication defect in the unintegrated candidate, not an expected-baseline error.

INT adopts the existing approved minimal-closure contract. Retain the actual raw source hyperlink opening/closing through checked source/root closure coordinate correspondence. Carry only genuinely needed inherited source bindings absent or different at the actual destination, preserving every authored attribute/declaration, QName, lexical value and relationship ownership. Existing restore_extracted_root may remove only proven redundant extraction closure. Keep generated direct-child namespace closure, all source/graph/guard checks and expected models unchanged. No global namespace/unknown-attribute filtering or source forcing. Freeze the bounded correction and complete inverse, then rerun the actual current baseline and mandatory alias/lexical controls. Any genuine unsupported binding contradiction remains an atomic refusal or separately reviewed contract fact. Preserve the failed72 cases and actual diagnostics, with no successful destination or LOCAL claim. NextQ922.

## Q-S961-INT-922, assert actual public textbox destinations

Register under S96.1 F-X389 from independent source-controls pass1 D1 at frozen comparison.rs:40241-40263. The new eight-case real-textbox test saves and reopens both public resolutions but relies on its second comparison as the only destination-value oracle. The approved A5/A9 contract requires literal destination checks. This is one test-contract defect, zero smells and zero nitpicks.

INT adopts test-only checks before each existing second comparison. Inspect the saved/reopened main-part XML at its actual unique qualified txbxContent inside the intended VML or DrawingML host. Require Accept New lead. and Reject Old lead., the correct direct body or block-control terminal shape, literal Write to the desk plus its actual local target precisely when accept differs from loss, otherwise Call the desk. with no link. Preserve surrounding Anchor. host context and source attributes, and require zero public revisions before the comparison. Retain all eight cases, real passive observer/nonempty outside-leaf/map assertions and existing second compare/input atomicity. No equal-text owner selection, Source construction, fragment reattachment, expected-baseline change or product edit. Freeze the bounded assertions for affected-only independent assessment, reusing the unaffected eighteen-case fixture review. NextQ923.


## Q-S961-INT-924, publish terminal drawing runs in their actual destination scope

Register under S96.1 F-X389 from independent controls qualification pass1 D1 at comparison.rs:19069-19108 and :23820-23861. The first real DrawingML direct-body gain fails its acceptance postcondition. Exact actual signatures differ only by one extra mc namespace binding. Standalone paragraph staging adds physical generated declarations before the actual enclosing drawing destination is available. The conservative drawing reader correctly retains that new physical dependency. Four complete VML cases remain qualified, while the other three DrawingML cases remain unvisited.

INT adopts a bounded private actual-destination context amendment for the selected terminal pair's run publication and hyperlink shell restoration. Specify exact current callers and real selected consumers before implementation, with independent contract closure. Preserve ordinary caller behavior, authored declarations, opaque QName meanings, local shadows, existing namespace checks and public acceptance guards. Avoid only proven generated closure already provided by the actual final lexical parent. No global declaration stripping, dependency clearing, model-only masking or reduced fixture. Actual pending XML and both public saved/reopened resolutions must qualify. No new public API or Native document.rs write is authorized by this finding.


## Q-S961-INT-925, preserve Native publication of a parsed alias owner

Register separate S96.1 F-X397 from independent F389 controls qualification pass1 D2 at comparison.rs:39913-39949, Native document.rs:4440-4500 and :4851-4915, and lower text.rs:29996-30065. Actual public save refuses the parsed paragraph with local q Word, z relationship and x opaque aliases before any comparison. The exact pre-call source and parsed model are retained. Typed canonical hyperlink spelling versus exact raw owner-marker correspondence is a source-supported explanation, not an observed internal candidate dump or a universal alias diagnosis. comparison_input:3462-3465 also requires ordinary staged preparation, so removing the eager save cannot bypass this obligation.

INT adopts a separate bounded normal Native publisher repair with genuine physical owner identity and source lexical custody, compatible positives and ambiguity/refusal controls. Preserve the original alias test and exact failed epoch. Do not relocate declarations merely to defeat replay, normalize expected source shells, weaken owner checks or claim comparison execution. F-X397 is M, regression, pending design and unclaimed. Its exact mechanism needs normal independent contract closure. Serialize its Native source ownership after F349 and reconcile against the integrated source. F389 alias qualification remains pending until the Native prerequisite actually works. NextF-X398 and nextQ926.

## Q924 approved private destination-context callable amendment

INT adopts independent Q924 contract pass1 with zero defects, zero smells and zero nitpicks. The complete affected contract closes through existing callers and helpers. This authorizes the bounded private implementation under the existing sole writer. Actual qualification, full microscope and scoped gates remain due. Current product is frozen comparison07b50d70 and revision2156f58e. Read current canonical Q924/Q925 before any eventual implementation. Actual diagnostics da2d6f71 show the DML accepted guard has exactly one extra mc namespace tuple. Four complete VML cases do not qualify DML.

### Concrete private signatures

```rust
fn paragraph_children_xml(
    paragraph: &CT_P, deleted: bool, metadata: &Metadata<'_>,
    terminal_context: Option<&NamespaceBindings>,
) -> Result<String>;

fn deleted_paragraph(
    paragraph: &CT_P, metadata: &mut Metadata<'_>,
    whole_stage: Option<&mut Option<WholeEnvelopeStage>>,
    terminal_parent: Option<&NamespaceBindings>,
) -> Result<String>;

fn final_paragraph<'a>(
    paragraph: &'a CT_P, kind: &str, move_id: Option<i32>,
    merged: PropertySide<'a>, metadata: &mut Metadata<'_>,
    whole_stage: Option<&mut Option<WholeEnvelopeStage>>,
    terminal_parent: Option<&NamespaceBindings>,
) -> Result<(EmittedOwner<'a>, String)>;
```

No other publisher signature needs a new optional operand. In particular, inserted_paragraph is not an actual Some consumer: the admitted new terminal entry is always final_paragraph. Do not add an unused terminal operand to it or to moved_paragraph. Existing deleted_body_content, inserted_body_content and marked_control_content keep their signatures and pass None at their ordinary paragraph delegates. At positively selected F389 old-paragraph sites, the caller can invoke the same actual deleted_paragraph primitive with Some directly instead of the unchanged ordinary enum dispatcher. Other content variants retain their original dispatch.

The four current children callers are moved_paragraph:13031, final_paragraph:14919, deleted_paragraph:19033 and inserted_paragraph:19051. Moved and inserted callers pass literal None. Deleted and final callers pass their computed optional context. Current ordinary compare_paragraph boundary replacement at:15377-15378 and every nonterminal/unadmitted/structural/provider call pass None. None executes the exact original paragraph_children_xml statements, including its original standalone publication_parent_at and revision_parent_scope, with no added source lookup or changed error order.

### Actual Some consumers and custody

Some is permitted only when the existing owned TerminalHyperlinkPair correlates the current entry to its actual old deletion or new final insertion and the alignment proves this deletion/insertion suffix. This is not a source flag or a heuristic based on the current text. Body compare_body_impl uses its actual source_bindings container frame. The extracted cell emitter uses its existing actual tc bindings. Block control uses its actual sdtContent bindings. These are the actual publication destination parents, not blindly the edited source parent. The pair still owns both actual source strings and source-parent bindings, so source and destination remain distinct facts.

Real Some paths are the body old whole deletion and final inserted entry, the cell old whole deletion and final inserted entry, and the block-control old whole deletion and final inserted entry. The old entry always has the inserted partner following, so it publishes through deleted_paragraph. The inserted entry is the physically final paragraph and publishes through final_paragraph. Existing kind, trailing/next-owner and held-owner checks remain before publication. Every ordinary move, ordinary unmatched paragraph, existing Field carriage and unchanged F388 None route retains its old path.

Each selected publisher already obtains its actual emitted paragraph opening through paragraph_shell(metadata.paragraph_source(paragraph)). Before mutable revision allocation, derive an owned content-scope vector from THAT actual opening and the supplied actual destination parent using actual_root_bindings. Pass only a short immutable borrow of this owned vector into paragraph_children_xml. No SourceSnapshots borrow survives a later id allocation, and no Metadata/RenderState field or persistent mode is added.

### Selected child writer behavior

For Some, retain all existing children construction, deletion conversion, modeled run span selection, source property checks, complete_run_selection and preserve_run_source. The changed operand is the actual final run-parent scope supplied to preserve_run_source. Direct runs use the actual emitted paragraph content scope. Runs in a hyperlink refine it with the actual qualified source hyperlink's local declarations, using the already admitted physical source paragraph/hyperlink/run coverage and actual active paragraph source for this same model key. The exact model run interval must correlate to one actual qualified source hyperlink envelope before its local namespace overrides are used. A missing, duplicate or contradictory association refuses. No equal-text search, array ordinal alone, canonical model spelling or invented Source certifies this context.

The existing IdAllocator::revision_parent_scope at:799 adds only the binding actually owned by the generated revision wrapper under its existing local_word_binding policy. This generated wrapper frame is applied to the proved run-parent context. Preserve authored run declarations and all QName/opaque-value meaning. preserve_run_source still finishes with retain_source_root_namespaces at:14610, but now strips only extraction declarations proven redundant at this actual destination. It must not strip declarations authored on the real source run or needed by a different binding. Do not simply remove mc by name or alter drawing_signature, normalized_package, guards, parser projection or reconcile_projected_drawing.

The immutable paragraph_children_xml source reads finish before tracked_paragraph_children allocates revision ids. Actual source checks and original Field/source work remain present, with no additional allowance or claimed performance result. If necessary qualification cannot be established, retain the structured contradiction rather than using a guessed context or falling through after partial output.

### Generated hyperlink-child placement

The existing restore_terminal_hyperlink_shells graph and raw-opening/root-closure coordinate proofs remain. Its current source_child call for each generated direct child at:23933 closes every inherited generated binding, which can itself recreate mc on the generated wrapper. Replace only that placement step with context-aware closure of the actual generated child slice. Determine its real generated-parent frame from the actual generated hyperlink, and its destination frame from the actual side-owned raw hyperlink opening plus the actual restored paragraph scope. Carry every inherited generated binding absent or different at that destination through the existing close_content_fragment_namespaces helper. Keep each authored local declaration on the actual child. Same bindings need no synthetic root declaration. Preserve QName and opaque-value meanings, current graph identity, generated interior bytes other than proven closure insertion, and checked disjoint final replacement.

This is still actual namespace closure, not omission of source checks. It must cover both direct prefix runs and linked runs before final physical output is reparsed. Existing model-only reconciliation at:26022 remains a separate non-text proof and cannot substitute for this physical placement. No global namespace filtering or expected-value change is allowed.

### Required qualification after adoption

Keep the actual failed DML packet and alias save failure immutable. Run only the affected DML body/control gain/loss cases after source is coherent, retaining real nonempty preceding observations, actual temporary marks, no in-chain leaves, exact maps, both literal saved/reopened destinations and actual second comparisons. Preserve the four already passing VML cases and basic72 applicability with explicit source correspondence. Mandatory alias/lexical/property tests wait for genuine admissible Native inputs and the separate F397 provider disposition. Ordinary None publisher byte/error controls and actual authored declaration/local shadow/QName cases must discriminate this amendment. Meaningful mutants, independent full microscope, scoped and final riders remain required.


## Q-S961-INT-928, distinguish drawing identity from a changed textbox on repeat comparison

Register under S96.1 F-X389 from the actual Q924 labelled repeat diagnostic, manifest fc55aecd9678be099c7900555ff177bdeaee9b646a37c7368c237435863b5dd6. Four VML cases complete. The first DrawingML direct-body gain completes Reject and reaches Accept's literal saved/reopened checks, then its second comparison emits two empty-text Body revisions. Root joined actual BOX.stderr:7153 to the installed main XML and verified that the complete deleted and inserted drawing runs become byte equal after the single docPr id10 to id9 substitution. The three further DML cases remain unvisited. The earlier unlabelled runtime HANDOVER overstatement is corrected by the later immutable packet, without rewriting the old seal.

Existing comparison output uniquifies drawing IDs at comparison.rs:1464 through Native document.rs:7907-7983. The fixture authors id9, while drawing_signature and run_content_signature retain the modeled doc_pr_id. Existing guard normalization separately clears drawing identity. These are source facts and the observed byte discriminator, not proof of the earliest producer or permission to globally ignore drawing metadata. INT requires independent actual-evidence and semantic-identity contract classification before selecting a bounded repair. Preserve genuine drawing changes, actual ID uniqueness, graph ownership, namespaces, geometry and opaque metadata. Do not filter resulting revisions, change expected zero, remove the repeated comparison or claim the alias prerequisite passed. BASIC72 was not run after the failed prerequisite. NextQ929.


## Q928 approved comparison-only drawing identity amendment

INT adopts the ended independent repeat-identity pass1 recommendation. Keep strict drawing_signature and run_content_signature semantics unchanged for source/generated correspondence, projected non-text preservation and diagnostics. The comparison-only callers run_signature and run_signature_with_options instead use a private content-signature path that applies only the existing semantic docPr-ID normalization to its Drawing arm. Default and nondefault options must use the same policy. Every non-Drawing arm delegates to the unchanged strict content policy, with existing comment, Field, whitespace and raw-content options retained.

Concrete private implementation seams in existing comparison.rs are comparison_run_content_signature(content: &RunContent) -> String and normalize_drawing_doc_pr_ids(drawing: &mut CT_Drawing). The former clones the existing raw-cleared Drawing signature, applies the latter and formats that semantic value. Other content uses run_content_signature. The latter sets only modeled inline/anchor doc_pr_id to zero. Its two current consumers are this comparison-only Drawing arm and the existing normalize_drawing_identity guard. The guard retains all fallible document/owner-specific relationship normalization in its original context. No empty owner or suppressed error is introduced. Source correspondence at preserve_run_source and strict projected drawing checks stay on their existing functions.

Actual package IDs and uniquify_drawing_ids_in_xml stay unchanged, including duplicate handling and checked exhaustion. All other drawing properties, source namespace dependencies, opaque metadata, geometry, name and relationship identity remain significant. Qualify inline/anchor ID-only controls under default and nondefault options, real non-ID differences, strict source/projected checks and actual published ID uniqueness. Retain genuine old-source RED, then rerun the unchanged BOX8 lifecycle on fixed source. BASIC72 follows only after BOX8 passes, through the same fresh binary. Alias18 remains the separate F397 prerequisite. No new public API, Native/lower edit, revision filtering, expected-value weakening or final-gate claim is authorized. Full implementation microscope, meaningful mutants and scoped verification remain mandatory.


## Q924 reopened paragraph-root publication closure

The independent control-scope pass1 reports one defect, zero smells and zero nitpicks under the existing Q924 invariant. Its packet directory contains q929 as a label only. Six BOX cases complete, while DrawingML block-control gain has the same single extra mc binding and the final loss remains unvisited. Root adopts the source-proved distinction between the raw paragraph in SourceSnapshots roots and its separately standalone-closed paragraph read copy. The actual final publisher copied the closed opening and the terminal compositor retained it.

INT adopts only a selected-pair final restore_extracted_root(&published, raw_source, destination_parent) after the compositor's existing checked hyperlink replacements. The existing three body/cell/control callers supply the actual destination, and the pair supplies the admitted raw physical paragraph. Never use its closed source_fragment or metadata read copy as the authored-root argument. Keep raw coordinate/tail, run/link coverage, actual scope, graph, gap and disjoint-edit checks. The existing helper removes only a root declaration absent from the authored raw opening and equal to the actual destination binding. Authored declarations, needed or shadowed bindings, QName spelling, nonnamespace attributes and current children stay exact. No ordinary None publisher, parser, guard, model signature, Source authority or public signature changes.

Retain all failed epochs, qualify authored-equal, local-shadow/needed-binding and unknown-attribute/current-child root controls, then the unchanged complete BOX8 lifecycle and BASIC72 only if BOX8 passes. Preserve six prior completed cases by applicability, the Q928 comparison-only identity separation and actual package uniqueness. Alias18 still waits for the genuine F397 Native repair. This is the same shared invariant at another publication stage, with actual independent reassessment and INT disposition before remediation. No new finding ID or GREEN claim follows.


## Q924 final selected-root publication ordering

INT adopts the ended independent publication-order pass1 after the complete stage inventory. Retain Q924. The immediate root restoration works, but later mark_previous_paragraph closes the old emitted paragraph again. The complete tracked OLD/NEW root census proves closure predates resolution, correcting the earlier partial Write-only attribution. The resolver retains the first root and is not the producer to patch.

Keep existing immediate hyperlink/source/graph checks. Capture transient old/new output-slot custody when each actual alignment entry matches the admitted pair and is pushed. Require one distinct actual paragraph slot per side, with the same suffix/held/mark conditions and existing owned raw side sources. Finalize only those two roots after all alignment and previous-mark mutations, before body/cell/control concatenation, interleaving and global offset rebasing. Use restore_extracted_root with the actual raw source and actual emitter destination scope. No text/source-ordinal owner search, persistent mode, recursive cleanup or generic mark/resolver change.

Preserve root attributes, authored equal declarations, needed/shadowed bindings, current properties/children, graph and ID generation order. For each changed entry prove the exact physical tail unchanged, validate retained leaves in that tail and use checked actual prefix deltas with shift_leaf_publications. Reuse the existing cell mark adjustment proof. Body/cell parallel per-entry publications stay correlated. Recompute control prefix offsets from final entry lengths before its existing shifts, rather than trusting pre-mark cached offsets or assuming no in-chain publications. Missing/duplicate slots, source contradictions, non-tail leaves and overflow refuse inside the unpublished candidate. Ordinary unselected/None paths retain prior behavior and first errors.

Qualify selected body/cell/control after the last mark mutation, both tracked roots, authored/shadow/needed and opaque-attribute controls, actual retained-leaf maps and both public destinations/repeat comparisons. Existing BOX six completed cases and all failed stages stay finite evidence. BASIC72 follows only a passing BOX8 prerequisite. Native alias F397, remaining local controls, mutants, scoped/full microscope and all final gates remain due. No additional finding ID, public API, Native source or Source authority is granted.


## Q-S961-INT-930, qualify the specified ignored-footer Field control

Register under S96.1 F-X389 from independent Field qualification pass1 D1. Controls3 comparison.rs:40716 assumes success for a standalone simple NUMPAGES Field mixed into the terminal hyperlink paragraph. The actual route marks it Uncarried, declines complete carriage and excludes it from the new terminal exception. The test fails before cache or public-resolution assertions. A valid load is not proof of an admitted operation. The actual diagnostic's extra xmlns:w tuple is a finite guard observation, not a new product defect or permission to weaken it.

INT adopts retaining the exact mixed-body original3/edited4 input as a characterized atomic refusal, with both valid inputs saved first, exact first error and immediate bytes/held-state checks. Implement the existing T5 positive separately with a genuine section-referenced footer NUMPAGES original3/edited4 and a supported field-free main-body hyperlink gain under ignore_fields. Prove real footer discovery/relationship/owner, retained original instruction/cache3 in pending and both resolved policy outputs, literal body destinations/target, save/reopen, empty revisions, corresponding original-cache policy baselines, repeat comparisons and edited-input stability. No orphan part, cache equalization, fabricated complex markers, Source flag or new publisher mechanism. Complete-carried positives and uncarried negatives remain separate obligations. Preserve all failed epochs and the nine passing refusal cases. NextQ931.


## Q-S961-INT-931, remove the unused test import before scoped lint

Register under S96.1 F-X389 from the actual controls5 compiler diagnostic. Frozen comparison.rs:40981 imports super::* inside terminal_link_raw_marker_and_held_refusals_are_atomic although the surrounding test scope already resolves its names. Current CHECK and LIB return0 with the unused-import warning. This is not a strict lint pass.

INT adopts deleting only that redundant local import, retaining the exact test inputs, expected refusals, immediate atomicity checks and production behavior. Preserve the original source and compiler warning. The next current compilation and scoped strict lint must establish the corrected result. No Field admission, carrier expectation, namespace or guard change is authorized by this lint repair. NextQ932.


## Q-S961-INT-932, assert ignored-formatting paragraph-mark output

Register under S96.1 F-X389 from independent controls5 qualification pass1 D1. Frozen comparison.rs:40817-40823 checks resolved right alignment but omits the italic final-owner paragraph mark and absent original bold. The subsequent comparison ignores formatting and cannot detect this missing literal assertion. The actual passed body therefore does not yet qualify that property-source obligation.

INT adopts adding exact saved/reopened paragraph-mark assertions to both independent resolutions, keeping the original differing inputs, literal text, right alignment, five revisions, effective-policy repeat comparisons and edited-input stability. Require italic present and original bold absent under the existing final-owner policy. This is test-only coverage work. Do not change production formatting, Field admission, carrier expectations or guards. Preserve the ended source/runtime and nonzero review. NextQ933.


## Integrated F398 private callable composition, 2026-11-27

INT adopts the implementer's concrete private union under the standing ruling. F398 is integrated at498e0af9 with comparison51e8a7fd and revisione38a9f33. The current concrete signatures above retain its existing whole_stage operand while adding F389's separate terminal_parent. paragraph_children_xml retains its four-argument Q924 signature. No public API, new mode, helper, trait, generic, module or allowance is introduced by this reconciliation.

The whole_stage operand receives Some only at the existing source-qualified ordinary Whole body/cell/control carriage sites, which pass terminal_parent None. A positively selected F389 terminal deletion/final insertion passes whole_stage None and its actual checked publication destination frame as terminal_parent. Every ordinary/move/unselected terminal operand remains None, without removing any existing F398 carriage operand. Other existing F398 publisher signatures and staging behavior remain unchanged. References above to a publisher not being an actual Some consumer concern the terminal operand, not F398's independent stage operand.

This disjointness follows actual selection. In frozen F389 comparisonca04, replace_changed_paragraph_runs at24347-24516 calls terminal_hyperlink_pair only when ranges.next_if does not select an accepted carried range. Its helper23943-23975 additionally requires a final matched gain/loss, marker disjointness and absence of modeled Field, Begin/End and simple Field shells. Integrated F398 body12583-12596 selects its stage only for carried original/edited owners with no move and ordinary_whole_owner. Cell21399 and control21992 use the same carried selection. Source and destination bindings remain distinct actual facts. Neither operand supplies Source authority, a guessed frame or a replacement for missing owner correspondence.

Retain both operation-local ledgers and their finalization. Complete applicable terminal shell restoration and Whole-source custody after the relevant mark/property mutations and before canonical final prefix-sum offsets and proof publication. Do not drop a stage to simplify the union, invent a shared authority or relabel the field-free terminal domain as carried Field coverage. Actual Some/None and ordinary controls must qualify this composition. The earlier no-new-in-chain-leaves premise applies only to the selected field-free F389 terminal outputs and still requires its nonempty preceding-leaf discriminators.

The resumed writer may change only comparison.rs, revision.rs and their existing libtests, plus its own progress and allowlisted analysis scratch. Preserve Base6f72c740 and all eight dirty stopped paths. Native Document7e1abb0b predates currentb128429f and the F397 alias prerequisite, so this two-file forward phase grants no current-union compile or runtime acceptance. Native Document/lower/regression/HLD carriers remain outside this writer lease while F395 owns its files. After concrete provider and writer reconciliation, Root grants unique-target native qualification. All A1-A12, T1-T12, fourteen mutants, independent implementation review, HLD impact and final union debt remain unchanged.


### Q-S961-INT-1118, F389 composed test return arity, 2026-11-27

Register this new S96.1 finding under F-X389. Actual current-union session14133 completed scoped Native lib check0, then lib test compilation101 with four E0308 diagnostics at worker comparison.rs:29485,29910,30187,31079. These retained F398 test calls still destructure two outputs from replace_changed_paragraph_runs, while the F389 composition returns three. All four calls pass actual None metadata. No catalogue or body ran, and this is not semantic RED. Source/config guards remained exact and both child commands were waited.

INT adopts the bounded test-only repair: bind the actual third terminal_pair output and assert None at each of these existing None calls, preserving every input, alignment/carriage assertion, production function and signature. Then recompile the affected lib and run the originally bounded catalogue/bodies on the exact repaired candidate. The first check remains applicable if production/source inputs are unchanged. Independent affected review and all remaining F389 implementation, controls, semantic faults, scoped gates and final acceptance remain pending. No provider failure, runtime pass or completion is claimed.


### Q-S961-INT-1119, F389 exact catalogue expectation, 2026-11-27

Register this S96.1 runner finding under F-X389. Actual repaired lib compilation in session24935 passed0. The following actual terminal_link_ catalogue exited0 and listed15tests, including all five requested exact selectors. The proposed runner expected17 and stopped before test bodies. Its summary records one command because the catalogue assertion precedes that stage's receipt append, although the actual list child completed and its raw output and source guards exist. Preserve the original exception, summary discrepancy and ended actual evidence. This is runner metadata failure, not product failure, semantic RED or body qualification.

INT adopts the actual positive15-entry inventory, subject to independent source/raw/wait authentication. Preserve all actual test names and exact five requested selectors. Do not recompile or relist unchanged source solely to correct the expected count. A fresh bounded five-body continuation must use the actual Cargo-reported artifact, authenticated candidate/config and individual waited outcomes. Remaining F389 controls, mutants, independent full microscope, scoped and final gates stay pending. No catalogue-only result is a passed body.


### Q-S961-INT-1120, F389 structural-control first failure, 2026-11-27

Register this S96.1 finding under F-X389. Actual five-body continuation session20235 ended1 after two waited bodies. Marker-identity inventory passed0. The nested/typed-cell control failed101 at worker comparison.rs:44570, on the exact preceding table/control substring assertion inside the selected cell. All35 source/config guards remained exact. Three later bodies were unvisited. The current failure message does not identify owner, gain/loss, pending/resolution phase or actual cell XML, so no product cause or fixture defect is yet established.

INT adopts bounded diagnostic enrichment of this existing assertion only, retaining identical fixture inputs, predicate and all other assertions. Capture actual owner, loss, pending, expected prefix and selected physical cell XML on failure. Then compile the changed libtest and rerun only this exact body on its authenticated candidate. Preserve the original failed body and prior passing marker inventory. Classify the actual first frontier before any product repair or assertion change. This supplies no weakened custody contract, semantic RED designation, completed control or final acceptance. All unvisited and remaining F389 gates remain pending.


### Q-S961-INT-1120 classification and bounded oracle correction

INT adopts actual independent report `.claude/reviews/F-X389-Q1120-closure-classification-pass-1.md`, SHAf94150326da23b2c06343cc053fe4ac0d9a33b76c6bd659a299fb01cd1924d34: one defect under existing Q1120, zero smells and zero nitpicks. The new literal test excludes the established standalone child namespace closure. Actual terminal-gain and ordinary no-hyperlink comparison both preserve the same preceding table with exactly two90-byte inherited w/x declaration tuples, one at tblPr and one at its paragraph, and every other prefix byte unchanged. This is no demonstrated new product defect, runtime None observation or pre-F389 predecessor execution.

Clarify unchanged nested-table preservation to retain its actual qualified child-closure boundary. Correct only the test oracle using frozen source, actual checked source/destination w=Word and x=urn:F389 agreement, absent authored declarations at the two exact qualified source openings, and those exact insertion positions/values. All other full-prefix bytes, authored/local/foreign/nonnamespace attributes, cell/tcPr/grid/neighbor/section and hyperlink/root custody remain exact. Before publication require the original source form. Post-publication qualified form requires the actual phase/scope facts. Missing, shadowed, extra, differently valued or differently placed declarations must fail. No arbitrary XML equivalence, global xmlns removal, unknown-attribute filtering, product publisher change or preapproval of an unvisited closure frontier is allowed.

Preserve all original failed epochs and the separate ordinary partner, freeze a test-only successor, obtain independent affected review, then run the failed controls on its exact current source. All four structural gain/loss cases, both public resolutions/save/reopen, alias and remaining controls, faults, full implementation microscope, scoped/integration and final gates remain pending. This closes only the cause-selection question, not the failed control or F389 acceptance.


### Q-S961-INT-1120, finite structural roster and phase ledger

INT adopts actual independent structural-roster contract report `.claude/reviews/F-X389-Q1120-structural-roster-contract-pass-1.md`, SHA0ead5a2303a364be45c120f695aec04523a34f4a0e4e29ded132941c11ca2b89, zero defects/smells/nitpicks in this bounded recommendation. Actual run6 passed LIB, three catalogues, table oracle2positive/15negative and the ordinary partner, then failed all four structural cases. Root authenticated all68members. Preserve all failures and unvisited resolution debt. Typed failures lack an explicit phase label. This is existing Q1120, with no new product defect or ordinary None publisher change.

Keep the qualified table helper unchanged. Extend only the complete frozen neighbor tc and preceding sdt forms, permitting the one actual90-byte w/x tuple on their physically proved sole paragraph opening. Require literal original p opening without authored declarations, exact source fragment, actual source/destination w=Word and x=urn:F389 scope at that paragraph including intermediate declarations, and every other full-fragment byte exact. Original/edited input stays raw. Any other closure frontier fails. For nested byte-identical neighbors, prove each separate outer/inner table-row-cell ancestor chain, direct-child counts/order and source-relative paragraph position. Equal text, sentinel equality or one matching cell cannot identify both owners.

Keep public compare, pending5, save/reopen and qualified owner/range/cardinality/namespace prerequisites outside custody catches. Catch only pure custody assertions per output phase, retain each failure and actual fragment, then reach independent Reject and Accept from fresh copies of the identical valid pending bytes. Each branch still requires actual resolve5, save/reopen, zero revisions, correct destination and mandatory second comparison. Failed prerequisites stop dependent steps. Final body fails if any required phase is unvisited or any failure remains. This improves observation reach without acceptance credit.

Prepare finite raw/closed positives and wrong-binding/shadow/authorship/missing/extra/position/content/width and physical-lineage negative controls, including a changed second nested neighbor while the first matches. Preserve all four fixtures, existing controls, edited-input identity and exact product source. Freeze a test-only successor, obtain independent affected source review, then actual source-bound runtime qualification. No source implementation, native pass, meaningful mutation, full microscope, scoped/integration or final sprint acceptance follows this amendment alone.


### Q-S961-INT-1120, final three captured custody windows

INT adopts independent finite contract report `.claude/reviews/F-X389-Q1120-final-windows-contract-pass-1.md`, SHAb38ac85e8f78de4e6be917c4345660774d1051cccc30a7f376a4583957854a6f, zero new defects/smells/nitpicks in the recommendation. Root authenticated all39 actual run8 members. Preserve twelve failed custody observations and twenty completed public phases. This is the same Q1120 test invariant, with no product/root-writer/None change or predecessor/runtime-operand claim.

Extend only three labelled physical windows. The unique final direct-body sectPr must retain its complete exact source opening, authored x declaration and x:section order/spelling, and all other section bytes. Source/destination body parents must bind w=Word, section roots w=Word/x=urn:F389. Do not require x on the body parent. Raw phases permit no insertion. Published phases append only the actual71-byte Word declaration before the existing root closing angle bracket.

The nested carrier's distinct outer-prefix and outer-terminator paragraphs must remain direct children1/3 around inner table child2, with exact parent chain/cardinality/order and full distinct frozen literals. Source/destination parent and root w=Word/x=urn:F389 must agree. Raw openings are literally w:p without authored declarations. Published forms permit only the exact90-byte w/x tuple at each actual root opening. Return/check actual physical ranges and compare every remaining byte exactly. Replace global section substring matching with qualified final-section range equality. Keep the existing table/neighbor/control rules and all public/phase failure requirements unchanged. Unknown phases or any further closure frontier still fail.

Prepare raw/published positives and negative controls for inherited/local shadows, source-authored w, modified/reordered/dropped authored section x attributes, missing/duplicate/extra/value/order/placement declarations, changed geometry/child order/payload/outer text, missing or displaced sections/paragraphs and wrong carrier lineage. No xmlns stripping, arbitrary equivalence, attribute filtering or unchecked source frames. Freeze the test-only successor, obtain independent affected source review and then actual source-bound qualification. Captured terminal QNames/text remain raw observations, not a native custody pass or a waiver of any unvisited assertion.


### Q-S961-INT-1127, F389 nontext observer first-error expectation

Register this S96.1 test finding under F-X389. INT adopts independent classification `.claude/reviews/F-X389-observer-first-error-classification-pass-1.md`, SHA01f2dbc1fec2bc5cea384abad5e45a48052c250228293bfc5422f930c8d539b3, one test defect and zero smells/nitpicks. Actual run10 waited three exact catalogues0 then observer body101. The whole preceding run correctly fails qualified text-leaf admission at revision.rs:841-851 before the later merge guard. No product fault or guard-order change is supported.

Correct only that negative assertion to require the existing `comparison range has no qualified text-leaf owner` error. Retain the whole-run range, actual qualified-leaf merge controls, later Author refusal, fixtures and all shipping bytes. Preserve actual failed run10 and its reached assertions without calling the body passed. Alias and complete-carrier tests were unvisited in run10 and require their own actual results. Freeze the tiny test-only diff, obtain independent affected review and run the actual corrected observer on its source-bound artifact. No accepted-observation expansion, Source authority, provider completion or final-gate waiver follows.


### Q-S961-INT-1128, F389 partial-selector affected-state assertions

Register this S96.1 test-coverage finding under F-X389. INT adopts independent affected report `.claude/reviews/F-X389-residual-controls-and-hld-affected-pass-1.md`, SHAac947ac4122100cedf044da68e95ed829e240e57ce34823f0b962e0626a5fe49, one defect and zero smells/nitpicks. The prepared partial-content and paragraph-mark selectors assert count, remaining IDs, unrelated held state and repeat0, but omit affected terminal text, hyperlink and surviving mark-kind/owner predicates. Correct membership alone cannot reject corrupted affected content. No product or native failure is inferred from this uncompiled source.

Add small independently expected predicates binding each real selected ID to its actual kind and physical owner, then inspect affected saved/reopened text, hyperlink and remaining mark/kind/owner state under the existing resolution policy. Retain current count, membership, held and repeat assertions. If actual admission refuses a partial operation, preserve and classify its first Result rather than inventing support. No shipping behavior or acceptance expansion. Keep the five original groups, honest earlier-marker frontier limit, HLD provider unions and all prior results. Freeze the test-only correction, independently review affected predicates and obtain source-bound native qualification before claiming coverage. All mutation, whole-microscope, scoped/integration and final gates remain pending.


### Q-S961-INT-1129, F389 shared-comment exact first Result

Register this S96.1 test finding under F-X389. INT adopts independent run13 classification `.claude/reviews/F-X389-residual-runtime-frontiers-classification-pass-1.md`, SHAecf76e2b188583f7d3611a8ec712baa0ae103996f8766b6ac211ac44aef0bbd4. Actual same-comment returns `comparison acceptance does not reproduce the edited stories at body story item[1]`, not the guessed paragraph-boundary error. Preserve that existing authoritative refusal, actual complete graph and separate same-name/same-id expectations. Do not move product guards. Keep the marker-isolation limit explicit. Same-comment post-error atomicity and the final two cases remain unvisited until corrected actual execution. No product defect is established.

### Q-S961-INT-1130, F389 complex-field setup ownership

Register this S96.1 test finding under F-X389 from the same independent classification. Original balanced complex Begin/End plus ordinary following text is Whole. The edited hyperlink outside End supplies the actual outside Owner and is Uncarried. Preserve fixtures and assert these real asymmetric premises, including actual Begin/End and edited Owner facts. Do not change field_balance, fabricate ownership or clear parsed Field data. Run13 failed at original setup, before any comparison, competing error or atomicity observation. Exact later Results remain hypotheses until actual qualification. No product failure or new input policy follows.

### Q-S961-INT-1131, F389 held snapshot current-story identity

Register this S96.1 test finding under F-X389 from the same independent classification. StoryRevision equality includes its operation-specific StoryId fingerprint. Successful body comparison changes that fingerprint even when unrelated id70, author, date, kind, text, part and owner remain intact. Correct all three successful-transition equality sites to retain stable revision payload and literal held source while validating each fresh snapshot against its actual current physical story. Preserve the original held snapshot's generation and all part/kind/owner, membership, selected-result and repeat predicates. Do not drop identity checks or change product fingerprinting. Keep full snapshot equality for unchanged immediate inputs after refusals. Run13 reached comparison, reopen and five generated revisions, then stopped before partial selectors or later held controls.

INT adopts these three test-only corrections with zero supported product defects and zero smells/nitpicks. Preserve actual run13, all seven independently passing bodies and every reached/unvisited limit. Freeze the combined narrow successor, obtain independent affected review and run only the three failed bodies plus any genuinely invalidated checks. All mutation, whole-microscope, scoped/integration and final gates remain pending.


### Q1129/Q1130, stage-aware complete-case observation

INT adopts independent run14 escalation `.claude/reviews/F-X389-run14-error-stage-escalation-pass-1.md`, SHA0bbf2a349c54b79582db435a05131a1a3de1586bc28c6aab5623ff7e2d4d39a3. These are the same two test first-error invariants, with no new ID or product defect. Unchanged-earlier joins same-comment at the actual acceptanceitem1 refusal. Name/id cases retain early boundary0. Complex alone has actual acceptanceitem0. A table producer guard executes before final whole-body acceptance, so competing and standalone table cases require their real stage-specific first Results, not an invented rule that paragraph order wins. Rename the misleading complex test claim as needed, without moving product guards.

Keep all five marker and three complex cases. Capture actual public Result and verify complete immediate-input atomicity before each exact negative error oracle. Use bounded per-case assertion capture and a strict final visited roster plus empty failure ledger to expose all independent frontiers in one build. Failed setup blocks dependent observations within its case and remains failed. Required disjoint success must reach genuine pending output before independent fresh Reject/Accept branches, retaining every literal/count/reopen/recompare predicate. Neither continuation nor message correction can turn an Err or failed stage into success. Exact unrun table outcomes remain hypotheses. All actual run13/run14 failures, held/partial success, remaining guards and final gates remain attributed.


### M09, original isolated model-raw witness preparation

INT adopts bounded static fixture recommendation `.claude/reviews/F-X389-M09-empty-properties-witness-callability-pass-1.md`, SHA7475a28c3442bbf87ba3c4cd2db263d53ac4840a7eebf3c3cc15475f771c058b. Keep the original isolated model-extra guard mutation and every other physical/Source/Field/property guard. A normally read first Empty Word pPr with only xmlns:x='urn:F389' can enter the retained non-root raw slot while satisfying the independent qualified-first-pPr physical grammar. A plain Empty pPr is the required supported partner. Actual post-read and post-comparison_input model/raw/physical/scope/source premises must qualify both gain and loss, with no model or Source forcing. Baseline actual first Result and complete atomicity, plus full positive lifecycle, remain unperformed obligations. A separately reviewed real compiled variant must reach those same qualified inputs and change the deciding public Result or semantic predicate before any kill. M09 remains held and zero kills until actual qualification, with no operator substitution or new admission policy.


### Q-S961-INT-1133, F389 raw-property first-error oracle

Register this S96.1 test-oracle finding under F-X389. INT adopts independent actual native15 classification `.claude/reviews/F-X389-native15-M09-classification-pass-1.md`, SHAa07c7d8a72d04ca6bda28b02bf4c3b05693f1491a3130c960bee39abd04761bf, one test defect and zero product defects, smells or nitpicks. Actual raw loss returns the existing `paragraph mark removal requires an adjacent paragraph` resolver error. The provisional comparison-prefix assertion fails before complete immediate-input atomicity. Actual raw gain returns `comparison acceptance does not reproduce the edited stories at body story item[0]` and passes atomicity. Preserve both real first Results and the unvisited raw-loss boundary.

Bind those exact direction-specific messages only after complete original/edited package and revision snapshot atomicity checks. Retain all16 normally loaded/prepared premises, both plain gain/loss full resolution lifecycles, real Result capture and the strict four-case visited/completed/empty-failure ledger. Preserve historical failed evidence. Freeze the test-only correction, obtain independent affected review and qualify only its invalidated body on a fresh source-bound artifact. No product guard, fixture admission, Source or operator change is authorized. Marker5 and complex3 actual native15 passes remain attributable to unchanged bodies. M09 stays held with zero variants and zero kills until corrected actual GOOD and a separately reviewed original isolated variant prove meaningful discrimination. Other guards may mask the operator, with no universal redundancy claim. Whole microscope, scoped/integration and final gates remain pending.


### Q-S961-INT-1135, F389 complex local test outcome type

Register this S96.1 local verification finding under F-X389. Actual scoped Clippy16651 returns101 on unchanged candidate3df49d5a with type_complexity at comparison.rs:44997, the local test closure returning Result of a four-member tuple. Source35/build221 PRE/POST remain exact. No product runtime defect is inferred from this lint failure.

Name the existing concrete test outcome type locally or use an equally small type-preserving simplification. Preserve all tuple members, actual control predicates and fixtures. Add no new public API, shipping file, generic, forwarding wrapper or lint suppression. Keep the actual failed lint and qualify the narrow successor with the required scoped Clippy rerun plus applicable affected controls. Reuse unchanged product and meaningful mutation evidence only after explicit source applicability assessment.

### Q-S961-INT-1136, F389 singleton range-slice test expressions

Register this S96.1 local verification finding under F-X389 from the same actual scoped Clippy attempt. single_range_in_vec_init reports the one-element Range slices at comparison.rs:49153 and :49225. Both are observer-control arguments and must remain one qualified range rather than a sequence of integer offsets.

Use an explicit singleton slice of the same actual Range, such as the standard slice::from_ref form, without collecting integer indices, changing bounds, weakening assertions or suppressing the lint. Preserve source owner/scope, actual inside and preceding ranges, refusal and positive predicates. Freeze both lint corrections together for independent affected assessment, run only invalidated local checks and retain full microscope/scoped/integration and final gates. These findings supply no new product admission or runtime policy.


## Current local delivery readiness, 2026-11-27

Recorded claimBase6f72c740 is preserved. F388 integration9d6c70db and LOCALb43cdc96 are actual ancestors. F395 adoption contributes23 already-canonical exact provider carriers. The eight F389-owned paths are this sole plan, comparison.rs, revision.rs and HLD03/04/10/12/14. Provider carriers are provenance composition, not23new F389 changes. Newer canonical HLD and registry material must survive integration.

Actual old-source baseline72 fails semantically at its identified run2 source. Current BASIC72, ALIAS18, complete-field, structural custody, literal owner/graph/property, held/selector, error competition, ignore and observer controls are source-bound local GREEN. Native17 sealed54-member result manifest4322d7512705b97977e0b19f52160d0985ffce9c617156b1dd107da3b2a249a8 records actual freshLIB, nested/typed structural body, observer body and strict scoped Clippy, all4waited0 at currentcomparison4bed3ced/revision57bb. Global fmt check, prose and generated-adapter drift checks pass. This is /verify --scoped F-X389 local readiness, not full sprint verification.

Independent full microscopepass1 SHA81a6640a classified all14 original actual mutations as meaningful semantic differences and found only Q1135/Q1136 local lint issues. Independent microscopepass2 SHA2f3e6027 reports0defects/0smells/0nitpicks and confirms repaired source plus applicability of the14 observations. M08 proves exact first-error ordering only. M09 proves both raw Results changing from actual baseline Err to Ok under its original isolated model-extra operator after all16premises and both plain lifecycles. The immutable campaign's zero-automatic-credit records remain unchanged. Root accepted the independent classification, not exit101 alone.

All local implementation checklist items are complete. Plan remains approved, feature remains in-progress and final checklist items remain unticked. The handoff is sprint-final-acceptance. The approved genuine LOCAL provider contract can support F390 only after Root integrates this actual source, records the prefix and proves source ancestry. No worker status/totals, AS_BUILT or SPRINT_TRACKER change occurs. All original final debt in the LOCAL contract and test plan remains mandatory, including installed/public parity, all13 union, Word/schema, immutable49/seven samples, F286 final quiet native/Python/resource run, SemVer/F321 and permitted final hosted CI.


## Integrated LOCAL provider checkpoint, 2026-11-27

INT integrated the independently reviewed source at0d0832db. Comparison4bed3ced and revision57bb remain exact to the qualified worker, while canonical regression coverage and newer F398 plan and registry material survive. Actual canonical all-targets/all-features scoped Clippy97203 passes with unchanged221 build/configuration roles. Independent integration microscope e326febe reports0defects,0smells,0nitpicks. The actual post-integration policy suite passes256tests with2skips. All named original local controls,14 meaningful mutations and clean microscopepass2 retain their explicit source applicability and M08/M09 limits.

Under the already approved genuine LOCAL exception, INT records provider implementation completion and clears its delivery owner. The integrated source must be an ancestor of the later F390 claimBase. This is neither final acceptance nor permission to omit a consumer or final rider. The plan stays approved, final checklist items stay unticked, and AS_BUILT/SPRINT_TRACKER entries wait for actual final union acceptance. Installed/public all13, typing/stubs, Word16.115/schema/native, hash49/seven samples, F286 final quiet NativeAll/PythonAll/RSS/timing and original budgets, WASM/package/rustdoc, three-host SemVer/F321, final hosted CI, verify full and sprint-review remain mandatory and pending.
