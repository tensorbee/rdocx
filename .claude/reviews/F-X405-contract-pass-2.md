# F-X405, full proposed contract, pass 2

**Reviewed**: Current sole draft11c6748d plus complete proposed image4bf6d8cc, accounting proposal588f695f5, preserved projection closure5, emission joins5 and recursive publication3. No amendment was applied.
**Verdict**: 1 defect, 0 smells, 0 nitpicks. Prior D1 and D2 are closed at the proposed policy level. New D3 prevents complete caller closure.

## Independence and identity

I authored no F405 mechanism. I independently reviewed the earlier combined contract and this successor. My separate F387 scratch proposal is unrelated and is not audited or approved here.

Authenticated all17 new manifest payloads, all31 source/normative records, the original22 source/toolchain inputs, old8 publication2 payloads and old4 accounting4 payloads. The current canonical bytes are the exact prefix of proposed image4bf6d8cc. All four supplied successor diffs regenerate exactly using their recorded headers. All21 selectors and four build configurations are unchanged. Q1325's paired None/Some section and Q1326's substantive mapped-receipt migration section remain byte-exact. Earlier reports retain their own scope and findings.

## Defects

### D3, the direct ordered projection and unit refresh still bypass the proposed account

`.claude/scratch/F-X405-design-closure-20261129/PRESERVED-PROJECTION-CLOSURE5.md:55`
`.claude/scratch/F-X405-design-closure-20261129/DRAWING-ATTEMPT-PROPOSAL5.md:105`
`.claude/scratch/F-X405-design-closure-20261129/DRAWING-ATTEMPT-PROPOSAL5.md:115`
`crates/rdocx-oxml/src/text.rs:8068`
`crates/rdocx-oxml/src/text.rs:8077`
`crates/rdocx-oxml/src/text.rs:8455`
`crates/rdocx/src/field.rs:22786`
`.claude/plans/F-X352-design.md:1174`
`.claude/plans/F-X352-design.md:1188`
`.claude/plans/F-X352-design.md:1190`

The preserved source census correctly proves that the effective-display fallback cannot enter the ordered nested_cached_projection branch through that particular caller. It does not prove the direct private helper or every public caller avoids that branch. The proposed closure nevertheless explicitly leaves nested_cached_projection with account=None.

refresh_cached_field_projection directly calls that helper. With an ordered owner, the helper unconditionally calls field_result_paragraph_text, which can parse a retained wrapper and reach the selected Body closure work. The public unit method then assigns cached_result and derived_parent_cache. This actual method has no creator, parent-taking Result core, refusal/no-update fallback or publication gate in the proposed table. Native apply_updates_to_field calls it at22786 after child updates and before normalize_cached_result_owner. Starting an account in that later normalization cannot account for earlier parsing or guard the earlier coupled cache assignment.

There is also a direct public cached-view route. cached_display_field_segments falls through its stored-only branch when an ordered Field has a current cache override, then invokes nested_cached_projection at8455. A direct cached_display_segments caller is not subject to the effective-display caller's no-ordered-fallback premise. The proposal's blanket legacy nonfallible getter rule omits the explicitly normative standalone held-Field acquisition/empty-fallback selection for that surface.

The inherited contract separately selects whole-Field acquisition and no-update behavior for the standalone unit mutator, a same-parent Result core for inherited mutations and a real cross-crate accepting seam. Those are not waived by retaining public signatures or by the later normalization finalizer. Before approval, close these direct ordered routes, their actual Native caller and healthy/refusal/poison/None/install behavior through permitted existing consumer boundaries. Preserve the valid stored-only effective-selection proof. Do not infer a parent from work, add a per-wrapper capacity, or claim the later normalization retroactively covers earlier work. This is a concrete proposed callable/lifecycle gap, not an observed product failure.

## Smells

0.

## Nitpicks

0.

## Prior finding disposition

D1 is closed at the stated numeric-policy level. Proposal5 uses checked K*B_model from actual held raw/context slots and excludes old normalization allowance, output and scalar credit. XML-root baseline/limit and scoped prospective commit remain separate. The iterative owner/slot acquisition has real finite input families, fallible scheduling, active/completed distinction, separate normalized-blob identity and immutable borrows that end before mutation. Root instructions and normative MODEL policy now agree. Implementation coverage and exact runtime observations remain future gates.

D2 is closed at the stated refusal-policy level. The Body mutex is separate from NormalizedOutputWork and the old Field sink. Short locks precede output growth, do not span recursion and do not trust poisoned counters. Old caught optional fallback and reached escaping Result retain their priority. Otherwise-successful roots, selected next output and actual installation/publication check the same sticky owner. Owned state is returned beside Option<plan>, so a no-plan result cannot discard the state before pending=false. D3 identifies a separate omitted path into those obligations.

## Not found

No additional defect was established in the following assessed areas.

- The explicit storage union is15 existing lower files. math.rs is justified by inaccessible private Preservation. Its concrete dispatcher covers Inline/Display, all13 expression variants, hidden arguments, matrix rows/cells and each private raw/context preservation slot on the same iterative frontier. Border/ruby public fields can be observed centrally. Equal separate storage and shared allocations have distinct stated accounting.
- Constructor acquisition includes actual instruction nested operands and supplied cached runs before nested validation. Setter acquisition includes original Field plus replacement runs, including empty replacements. Scoped identity and actual Weak receipts migrate together. These are proposed operands and lifetimes, not currently implemented APIs.
- Q1325's uniform current None policy avoids assignment-history inference. Some/replacement/deletion and complete child captures remain distinct. Main Body metadata is not transplanted onto glossary or textbox wrappers. The public CT_Body source break, exhaustive patterns, Clone/Eq, frame swap/cache/currentness and rollback duties remain explicit.
- Original input scope and destination naming stay separate through typed/raw/property/control/table/revision/Field/section publication. Q1326 retains the actual foreign map transform, returned-map chaining, thirteen moved-method callers and synchronous consumed-range receipt. Body finalization cannot replace map consumption proof.
- The channel control uses real admitted input and actual optional parser and section-reader callables. Its deliberately lowered private limit is a mechanical channel negative, not default-budget public RED. Full public counterparts retain independent first-frontier qualification. T2/T3/T8/T9/A10 and distinct record/namespace/output units remain explicit.
- All A1-A12/current LOCAL, original F352 A1-A9 and future F339 A6 LOCAL, F338 A3, F362 provider adoption and terminal gates remain required. No absent F362 terminal is used as a callable. Installed/native/Word/schema/hash49/resource/RSS/SemVer/full and public-source-break release duties remain due.

## Disposition

Normal authoring must close D3, then a different affected review must assess its successor before Root full approval. No source, canonical plan, progress, status or runtime artifact was modified. No Cargo, target, process sweep, Word, cleanup, commit or push occurred. Only this review was written. END.
