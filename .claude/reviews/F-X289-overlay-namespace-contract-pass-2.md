# F-X289, overlay-namespace-contract, pass 2

**Reviewed**: `/private/tmp/s961-f289-overlay-namespace-proposal-1/PLAN_AMENDMENT.md` revision 2, sha256 `4d7ee12531afff7e58c6f2c9a9651b5fd3a3d0e870d48e854d40ef64264fc0d3`, against pass 1 input `PLAN_AMENDMENT.v1.md` sha256 `90afbe55d5c540c5f541ac7bd4dd2b6562a82b38e0fdc3f9db2a5b289df8e6ba` and `F-X289-overlay-namespace-contract-pass-1.md`. Sources reread: worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x289-codex` `crates/rdocx/src/field.rs` (entry_boundary_toc_edits 12540-12737, toc_fragment_scan 12750-13056, toc_overlay_entry_properties 13059-13184, toc_overlay_tab_particles 13219-13271, rebuild_toc_reporting_rebuilt 3397-3415, issue289 tests 23928-23945), `crates/rdocx-py/tests/test_core.py` (19006-19052, 19198-19275), canonical `crates/rdocx/tests/regression_test.rs` (402127-402178, q-only documents at 16938 and 17075), and `/private/tmp/s961-f289-public-original4-preparation-4/attempt-1` (case directory listing, OUTCOMES.json, `273-toc-merge0-styled0/first-rebuild.docx` sha256 `a5278e21079c6b692e6bb74af0af4f2ff65ec0c03a3b632efe110f0014b8408d`). Worker field.rs line numbers unless marked. No cargo, product code or test was run.
**Reviewer**: claude independent contract reviewer subagent
**Verdict**: 1 defect, 2 smells, 2 nitpicks

## Pass 1 finding status

| ID | Status | Evidence in revision 2 |
|---|---|---|
| D1 | Closed | The rule is keyed on prefix `w` in `old.namespaces`, not the `bindings` parameter (Mechanism paragraph 1). A16 adds the tabs-root shadow, its converse, the q:tabs alias with `w` unbound and a default-namespace root. A18 is the first-rebuild no-change control. Every row names its rejected implementation. Fixture reachability constraints are raised separately as S5. |
| S1 | Closed for the disposition, reopened as D2 for the gate | Each caller is dispositioned (12678-12681, 13085, 13093, 12092, 12104). The keep_end_root consequence is now acknowledged, but the A17 control chosen to decide it cannot reach keep_end_root. See D2. |
| S2 | Closed for the repair, open for the A17 exemption branch | The 71-byte per-stop delta, unchanged first rebuild of the four, 142-byte Word-style delta and one-time convergence are stated. The exemption branch delta is incomplete. See D2. |
| S3 | Closed, one residual moved to N4 | HLD 04 and 12 placement (both in plan:179-190), riders, worker acknowledgment and supersession of plan:392-394 and 436-437 are present. |
| N1 | Closed | A7 (plan:450), A13 and test_core.py:19263 are cited. |
| N2 | Closed | "omitted only when the scope maps prefix `w` to exactly that URI". |
| N3 | Closed | The F-X213 test at regression_test.rs:402127 is named, with the reason it was blind and an instruction not to weaken it. |

## Defects

### D2. The A17 evidence gate cannot reach `keep_end_root`, so its branch is predetermined and the effect it is meant to decide stays untested

`keep_end_root` is evaluated only when `entries.len() == 1 && merge_begin && merge_end && !single` (field.rs:12638-12642), and it reads only `end.has_non_namespace_attributes` and `end_scan.has_opaque_properties`. A17's input is "one-entry complex TOC whose first rebuild inserts a whole w:tabs root, then repeat and reopen-then-rebuild". Tracing it through the source:

- If the first rebuild is a two-root span with one entry and both roots merge, the end root is removed and its tail moved into the begin root (field.rs:12718-12734). Every later rebuild of the same source is `single`, so the `!single` term is false and `keep_end_root` is never evaluated.
- If `keep_end_root` is already true on the first rebuild (for example a Word `w:rsidR` on the end paragraph sets `has_non_namespace_attributes` at field.rs:12173-12178), the end root is kept in the generic topology (`merge_end` false at field.rs:12643, end bytes copied verbatim at field.rs:12693-12695). The 13085 insertion lands only in the begin root (`first_reused`, field.rs:12657-12666), which `keep_end_root` does not read, and the end condition is unchanged on repeat.
- A decorated `w:tabs` can reach `end_scan` only when an earlier rebuild with two or more entries reused the end root (`last_reused`, field.rs:12667-12673, inserting via 13085). But with the same source, a repeat again has two or more entries and `keep_end_root` is not evaluated.

So no same-input repeat can flip `keep_end_root` because of the 13085 declaration. A17 is GREEN on the current source for every implementation, the "no exemption change" branch is selected by construction, and its "Wrong implementation rejected" cell names an implementation the fixture cannot observe. The real effect needs a changing source. An example is a two-root TOC with two heading sources whose end pPr holds only `w:pStyle`. The first rebuild inserts `<w:tabs xmlns:w=...>` into the end root. Then one heading source is removed and the TOC rebuilt. Compare the resulting topology with the same document authored with an undecorated `<w:tabs>`. With only pStyle and tabs in the end pPr, the decoration alone sets `has_opaque_properties` (field.rs:12894-12912, exemption limited to field.rs:12878-12881), so the decorated document keeps a separate end root while the undecorated control collapses.

The branch contract is also incomplete in the other direction. Extending the exemption to `xmlns:w` on a depth-2 `w:tabs` also exempts user-authored `<w:tabs xmlns:w="W_NS">` in source documents, not only generated roots. For such an end root with one entry, the first rebuild would change from kept-separate to collapsed. That contradicts "Either branch keeps the first-rebuild bytes unchanged" and "its only effect is the unchanged repeat topology already required" (Behavior change paragraph). A18 does not cover it, because the four originals and the shell carry `w:spacing`, which already sets `has_opaque_properties` through field.rs:12921-12931.

`.claude/commands/design.md:66-71` requires answerable factual questions to be resolved from primary sources before approval. This one is answerable now. Required: decide the branch in the contract. Either keep the decoration-dependent topology as disclosed pre-existing F-X213 behavior outside this repair, or adopt the exemption with a changing-source fixture like the one above plus its undecorated control, and state the first-rebuild delta for user-authored decorated end tabs.

## Smells

### S4. The exact-four rows of A15 and A18 have no carrier or retained reference that the amendment allows

A15 includes "the exact first-rebuild output of 273-toc-merge0-styled0" and A18 requires "first rebuild of each exact original four input ... byte-identical to the current source's first rebuild". The amendment says to use existing field.rs tests and selects no new file. The original four are not in the repository. The only consumer is the Python public carrier, which receives them through an external input path (`crates/rdocx-py/tests/test_core.py:19006`, `19198`). The native F-X289 tests build synthetic shells (field.rs:23928-23945). A field.rs test therefore cannot hold these rows without a new fixture file or an external-input hook, neither of which the amendment selects.

There is also no retained reference for three of the four. Preparation-4 stopped at its first case, so attempt-1 holds only `273-toc-merge0-styled0/first-rebuild.docx` (sha256 `a5278e21...8408d`). OUTCOMES.json has two entries and there are no other case directories. Required: name the carrier for the exact-four rows (the installed public carrier through the reviewed preparation successor), and pin the pre-repair reference. That means either the retained preparation-4 artifact for merge0-styled0 plus a pre-repair producer capture for the other three, or a same-run pre-repair versus post-repair comparison with both producer identities recorded.

### S5. A16 fixtures do not reach the retained-tabs branch unless the fixture constraints are pinned, and the row has no reachability witness

Each A16 fixture reaches field.rs:13116 only under constraints the row does not state. If any is missed, the input silently takes the generic or refusal path, and "exact old refusal and fallback elsewhere" lets the row pass without exercising the rule.

- **Tabs-root shadow.** The root must be an alias such as `<q:tabs xmlns:q="W_NS" xmlns:w="urn:foreign">`. Its retained stops must also use the alias (`q:tab`). A `w:tab` under the foreign `w` resolves non-Word inside a tab stop and sets `blocks_replacement` (field.rs:12852-12857). A `xmlns:w` declaration on a depth-2 tabs owner is opaque but not blocking (field.rs:12894-12918), so the aliased form is reachable.
- **Converse.** The foreign binding must sit on the paragraph or pPr root, and the style must be an alias such as `q:pStyle`. A `w:pStyle` under a foreign `w` is not a Word entry style (regression_test.rs:402133-402134 count 0), so the paragraph is not `is_entry` (field.rs:12570-12577) and nothing merges.
- **q:tabs with `w` unbound.** XML namespaces cannot undeclare a prefix, so `w` must be unbound in every ancestor. That means a document that never binds `w`, like the q-only documents at regression_test.rs:16938 and 17075.
- **Default-namespace tabs root.** This discriminates the URI-only rule only when `w` is not bound to W_NS in scope. Under an ordinary root that binds `w`, it degenerates to an A15 case.

Required: state these constraints in A16, and add a reachability witness to its observable. The A15 clause "unchanged retained tabs opening, closing and opaque bytes" serves this purpose, because only field.rs:13240-13268 retains the source tabs tags.

## Nitpicks

### N4. The F-X213 completion trail is still unstated (residual of S3)

Revision 2 records that the rule reaches Word documents outside the heading-simple grammar, but not that completion metadata (AS_BUILT and the capability evidence) records this as a behavior change to the done F-X213 capability (`docs/sprints/BACKLOG.md:784`). One sentence in the Behavior change paragraph closes it.

### N5. The S1 disposition reason is slightly wrong for 12678-12681

The amendment says these callers "insert whole roots once and are repeat-stable". The generated runs at field.rs:12678-12681 are not inserted once. They are regenerated on every rebuild inside the replaced result range (field.rs:12696-12700), and that is why they are repeat-stable. The conclusion stands, but the reason should match the code.

## Not found

- **Rule soundness after revision.** Keying on prefix `w` in `old.namespaces` is sound. `old.namespaces` includes ancestors, the paragraph root (field.rs:8624-8654, 12152-12172), the pPr root and the tabs root (field.rs:12803-12836). An empty filtered map is an identity in `xml_fragment_with_namespaces` (field.rs:8729-8746).
- **A18 discrimination.** A18 rejects the over-broad variants it names. The shell's first rebuild is `single` with two entries, so it exercises field.rs:12678-12681, the 13085 insertion and the moved-root closure at field.rs:12704-12711. A filter applied in the shared helpers or at those callers changes those bytes. The issue is only its carrier and reference (S4).
- **A15 RED/GREEN.** Still correct for the shell and Word-style fixtures (runs/canon.log:472, 1161, 1399).
- **Hash expectation, scan exemption retention, and adoption inside F-X289.** Unchanged from pass 1 and still correct.
- **Wrong-implementation column for A15, A16 and A18.** Each names an implementation its fixture can observe once S5's constraints hold. Only A17's entry is unobservable (D2).
- **No new story, edge, file, module, API or flag beyond what is noted in S4.** None is introduced.
