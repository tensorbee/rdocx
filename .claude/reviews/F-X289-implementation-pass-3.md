# F-X289, implementation, pass 3

**Reviewed**: an affected pass covering two changes, the composition onto canonical a8c85ef8 and the retained TOC tab-stop namespace scope amendment. The worker is at HEAD 03384b05 with nine dirty files, 2696 insertions and 46 deletions.

| File | +/- | sha256 |
|---|---|---|
| crates/rdocx/src/field.rs | 1288/20 | 3e990047ffc8c39823e420e410cfbfbee9c8d7335c221e41087f99c2d690efa9 |
| crates/rdocx/src/document.rs | 974/16 | 9df7fed9d9ce59c3f3f8e8adf3bea42c8828617a912e01c8cf5377a80123ef90 |
| crates/rdocx-py/tests/test_core.py | 253/0 | faee3736932d9ddf378d57ba22838ec5942f4a8a9aea9b17b29a91a4735c18e9 |
| docs/hld/03-architecture.md | 33/4 | e113413530985159e4b4af97e54120f971b137d69f72db556c6191407aceff03 |
| docs/hld/04-opc-and-packaging.md | 40/3 | c5f8ef1d8cff0c2b3f1ad43be275cbf7ddd8d940bf16fae53417d6e8328e319d |
| docs/hld/08-rendering-spec.md | 13/0 | 5fbc06cac8f279693dd413965cb9a63253a867417af6582ae148a009e24677f2 |
| docs/hld/10-bindings-spec.md | 22/0 | 32cd316954eeeff31786453dc323403b1d20518a508a8bc321bf761301650d26 |
| docs/hld/12-testing-strategy.md | 57/1 | af1cd9cd42eb41c18103699b28d4273c5cafbfd98090939212ff57b7485a0a19 |
| docs/hld/14-development-backlog.md | 4/2 | e12363eb668160a6b51a3b98eb731c5fe3eaa9ee3e39b15132f10a6741da16ba |

Contract: `.claude/plans/F-X289-design.md` at sha256 07e826dd...8d4c. I read its "Retained TOC tab-stop namespace scope amendment" (lines 576 to 741) in full, together with the A17 correction (743 to 757).

Composition custody: `/private/tmp/s961-f289-compose-2`. I read RESOLUTION.md, COMPOSE.json, MERGE_STATUS.txt, MULTISET.json and COPIES.sha256, and I diffed the canonical field.rs against the base. The worker input field.rs is f38afc82, so the S1 fix from pass 2 was carried.

Overlay evidence: `/private/tmp/s961-f289-overlay-fix-1`. I read CONTROLS.json, runs/RUNS.json and the verdicts in run 005. The pass/fail summaries come from runs 017 to 026. I also read OVERLAY_BEHAVIOR.final.patch (7e3698b3), HLD_FINAL.patch (a0ab4ce8) and THROWAWAY_PROVENANCE.corrected.txt.

**Reviewer**: claude independent microscope subagent

**Verdict**: 0 defects, 1 smell, 2 nitpicks

## Defects

None.

## Smells

### S1, closed in pass 2, still closed
`crates/rdocx/src/field.rs:3417`

Composition carried the remediated field.rs unchanged in substance. Canonical changed field.rs only by converting ten `flush_to_package` and `prepare_staged_package` calls to take `None`, and git merge-file reported CLEAN. The guarded commit, the `rebuilt` propagation and the cfg(test) seam at :2757 and :10546 are all intact.

### S2, the HLD 04 rule overstates when alias and default-namespace tabs roots keep the declaration
`docs/hld/04-opc-and-packaging.md:2214`

The new sentence reads "An unbound, shadowed or foreign `w`, an alias tabs root and a default-namespace tabs root keep the full declaration." As written, every alias tabs root and every default-namespace tabs root keeps `xmlns:w`. The code does something different. `crates/rdocx/src/field.rs:13239` omits the declaration whenever `old.namespaces` maps the prefix `w` to WordprocessingML, whatever the tabs root's own spelling.

The plan text at :621 to :625 attaches the alias and default-namespace cases to the condition "when prefix w is unbound, shadowed or rebound". The test pins the opposite outcome for an alias root too. A16(b) at field.rs:24472 is an alias `q:tabs` root that binds `w` to WordprocessingML, and its generated stops carry no declaration.

A reader of the spec would therefore predict the wrong bytes for A16(b), and for a default-namespace tabs root under a `w` bound to WordprocessingML. Reword the sentence so it is keyed to the binding of `w` alone, for example by saying that the alias and default-namespace roots keep it only when `w` lacks that binding there.

## Nitpicks

- `crates/rdocx/src/document.rs:3014`, retained from pass 1 and still applicable. The private `scan` helper carries `probe` and `advance` parameters that only the cfg(test) observer uses.
- `crates/rdocx-py/tests/test_core.py:19193`, retained from pass 1. The file is unchanged. The outside-styles regex can absorb a self-closing `w:style`, which can only cause a false failure.

## Composition

- **Merge was clean.** All nine files merged CLEAN with zero textual conflicts.
- **Only intended changes to the F-X289 lines.** In the document.rs change lines, the only difference from pass 1 is the 11 `flush_to_package(None)` test calls and a whitespace-only rustfmt reflow of one of them. I confirmed this by sorting and diffing the change lines of both passes. MULTISET.json shows identical added and removed counts (2252 and 44) outside those lines.
- **`None` is the correct argument.** Under F-X297 only an ordinary saves_as creates `SavePartReadReceipts`, and the receipts carry only settings, web settings, comments extended and custom properties. The styles block and its classifier, helper, copy, reread and cache are byte-identical to pass 2. F-X297 does not read or prove the styles part.
- **No new production receipt sites.** F-X289 adds no production call that would need a receipt.
- **Tests still pass after composition.** The styles_append, fx297, fx282 and styles controls all passed on the composed tree (runs 007 to 010 and 019 to 021).

## Overlay against the amendment

**Mechanism**: `toc_overlay_tab_particles` (field.rs:13219) has a single change. It now closes the generated stops against an empty map when `old.namespaces` has `w` bound to `W_NS`, and against `canonical` otherwise.

- **The rule is keyed on the prefix.** `canonical` holds only `w`, so N2 holds.
- **`old.namespaces` covers the full retained scope.** `toc_fragment_scan` starts from the caller's `scan.namespaces`, which is the pPr scope derived from the paragraph's full inherited bindings. It then adds the declarations on the depth-1 tabs root, which is the retained root itself, because `children` keyed `tab` are its direct children. An empty value removes the binding. So D1 holds.
- **No bytes change when the binding is already present.** `xml_fragment_with_namespaces` with an empty map returns the stop bytes unchanged.
- **Retained tags and opaque children keep their source bytes.** The retained tabs opening and closing tags and the non-tab children are copied from `original` as before.
- **Shared helpers and the scan exemption are unchanged.** `toc_close_fragment_namespaces`, `xml_fragment_with_namespaces`, the whole-root insertions in `toc_overlay_entry_properties` and the `xmlns:w` exemption in `toc_fragment_scan` have no hunk, so D2 holds and the scan exemption remains.

**A15** (:24334):
- **Shell.** It requires the first rebuild to insert exactly one `<w:tabs xmlns:w=...>` root out of two. It then requires rebuild 1, rebuild 2 and reopen-then-rebuild to equal that first output, with no decorated generated stop.
- **Word-style TOC.** The plain and opaque Word-style fixtures require two generated stops without `xmlns:w`, plus repeat and reopen identity.
- **Reach proof.** The opaque variant proves the overlay branch was reached: `<w:tabs xmlns:p="urn:producer" p:mark="keep">` and `<!--keep-->` each appear twice, and generated content never produces either.
- **RED before the repair.** Run 005 was RED on every sub-case. The shell went 2326 then 2468. The Word-style fixtures carried two decorated stops.
- **Wrong implementations rejected.** It rejects the current closure, and any rule that still declares `w` when the scope binds it.

**A16** (:24448):
- **Reach proof.** Each fixture asserts two occurrences of its exact retained opening and closing tags (for example `<q:tabs xmlns:w="urn:foreign">`), which generated content cannot produce. It also asserts that the old stop is gone, which proves the branch ran.
- **Declarations and resolution.** It asserts that a declaration is present exactly when expected, that each stop has exactly that many `xmlns:` attributes, and that no `w:tab` is unresolved.
- **Filtering on the pPr `bindings` parameter fails in two places.** In (a) the stops would resolve to `urn:foreign` without a declaration. In (b) they would gain a redundant declaration.
- **A URI-only rule fails in (c) and (d).** In both, `w` would be unbound or foreign.
- **The current closure fails in (b).** That was the observed run 005 RED, with (a), (c) and (d) GREEN.
- **The fixtures match S5 and N7.** (d) uses alias-qualified stop attributes.

**A17** (:24556): it asserts one inserted root, then byte identity across repeat and reopen. Run 005 was RED, going 1363 then 1434. That matches the corrected contract text at plan :663 and :743 to :757. It rejects any rewrite or reclassification of the inserted root on repeat.

**A18** (:24589): it pins the length and sha256 of the first rebuild for both shells. These were captured pre-repair in runs 001 and 002, and A18 was GREEN in run 005 and in final run 017. This rejects an over-broad fix in the shared helpers or the whole-root insertions.

**Final evidence.** The final GREEN runs at field.rs 3e990047 are 017 (issue289, 12 passed), 018 and 022 (toc), and 023 (the untouched F-X213 `toc_entry_boundaries` test). Check (025), clippy (026) and fmt (024) also passed. The throwaway post-repair field.rs is byte-equal to the worker field.rs, per the corrected provenance.

**HLD 12** (:831 onward) describes the A15 to A18 controls and the original-four carrier accurately. **HLD 04** is accurate apart from S2. The HLD 03 and 10 hashes changed only because canonical F-X297 edited those files. Their F-X289 line counts (33/4 and 22/0) are unchanged.

## Not found

The delta raised no correctness, panic, ooxml, structure or contract-conformance findings beyond S2. There is no new file, module, trait, API or flag. Schema child order of the stops inside the retained root is unchanged, and so are the opaque particles.

## Not completed

- A15 and A18 for the exact original four, which need the installed public carrier through a reviewed preparation successor reading REFERENCES.json. test_core.py is unchanged, and the successor is external and not yet run.
- Fresh Native and CLI outputs.
- The final hash harness, which is expected to be unchanged.
- The pass 1 items: the styles hash keys, F286 composition, the labelled behaviour commits and the final union.
- This reviewer ran nothing.
