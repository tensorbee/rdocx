# F-X320, all aspects, pass 2

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x320-claude`, branch `work/f-x320-claude`, claim Base 615790ca (fast-forwarded from 4c046584 after F-X329 integrated). 6 files, 1612 insertions and 31 deletions: `crates/rdocx/src/document.rs` (1595 lines changed), `crates/rdocx/src/comments.rs` (2), `crates/rdocx/tests/integration_test.rs` (8), `crates/rdocx/tests/regression_test.rs` (12), `crates/rdocx-py/tests/test_core.py` (2) and `docs/hld/04-opc-and-packaging.md` (24). `git diff 615790ca` in the worker hashes to sha256 52f5eb2584f42ffb40db584e475d7ebf1f6376811aaf3c6a0d5f03ee726dccc3. The worker HEAD is 615790ca and its status shows only those 6 files. The contract is `.claude/plans/F-X320-design.md` revision 5 with its INT approval and the "INT clarification, microscope pass 1 scope" section (canonical 1b576202).

**Verdict**: 0 defects, 2 smells, 2 nitpicks

Line numbers below are in the worker tree with the diff applied.

## How this pass ran

Three exports under `/private/tmp/s961-f320-mic2-*`, each made by `git archive 615790ca`, each with its own target. The fix export had the worker diff applied with `git apply`, and every changed file then compared equal to the worker tree with `cmp`. The base export had no diff. The mutant export was a copy of the fix export with one edit. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. Throwaway probe modules were appended to `document.rs` in the exports as lib tests. All exports and targets were removed with `rm -r` afterwards.

Recorded results, from runs in this pass:

- On the fix, 9 passed: `fx320_story_editor_writes_only_needed_namespace_declarations`, `fx320_writer_root_declarations_follow_the_writer_order`, `fx286_related_checked_reference_keeps_literal_cell_source`, `issue437_qualified_foreign_extension_keeps_opaque_source_scope` and `word_comment_candidate_is_bound_to_recorded_sha`, which still regenerates the A9c candidate at 1189834a, plus the probes. From the `integration_test` binary, `template_range_copies_get_their_own_header_and_references` (F-X329's 70-leg test) and `content_control_create_round_trips_each_placement` (A9b) passed, 2 of 2.
- The new strip was called directly on 17 fragments, comparing the expanded name of every element and attribute, and the namespace of every `mc:Ignorable` and `Requires` token, before and after, under the given parent scope. Equal on all 17, with nothing unbound. The fragments covered:
  - runs nested in `w:hyperlink`, `w:ins`, `w:smartTag`, `w:sdt`, `w:fldSimple` and `w:del`
  - a prefix rebound by an element between, and rebound back
  - a run whose prefix is bound to another URI, and `w` rebound by an ancestor
  - the default namespace, and a default cleared with `xmlns=""`
  - `m:r`, runs in `mc:Choice` and `mc:Fallback`, and `mc:Ignorable` on the run itself
  - a binding the parent lacks, and runs in a text box inside a drawing
  - two roots with a comment, `>` in an attribute value, and single quotes with spaces around `=`
  - an `ns0:r` under a parent that binds `ns0`

`{W}` below stands for the Word main namespace URI.
- End to end on fix and base, `edit_story_paragraph` and `add_story_bookmark` on 9 paragraph shapes (hyperlink, `fldSimple`, `smartTag`, run-level `sdt`, `ins` with `del`, `mc:AlternateContent`, `customXml`, a `w:pict` run, a foreign run child), each under a `w` root and an `ns0` root, 36 edits per tree. Every save reopened. The fix saves 0 run or item declarations on all 36, the base 6 to 8 each. Editing the paragraph that holds a DrawingML text box saves no nested `<w:p xmlns`.
- Two edits that commute on the model, run in both orders. On the fix, the `ns0` caption with `add_story_bookmark` or `edit_story_paragraph`, each paired with `add_paragraph`, saves one result whichever comes first (935 bytes acc8b61b and 898 bytes b4b47091). The base differs by order (5 against 10 run declarations). The retained `w:pict` paragraph still differs by order on the fix (S1).
- N1. The strip's time on paragraphs each carrying a run declaration is linear: 0.33 s, 0.95 s, 1.46 s and 2.72 s for 4000, 8000, 16000 and 32000 roots in a debug build. Pass 1 measured quadratic growth.
- The writer's pass 2 evidence was inspected. `base-integration-full.outcomes` and `fixed-integration-full.outcomes` are identical (601 lines), and so are the `regression` pair (2540 lines). `fixed-lib-full.log` reads 1217 passed, `python-pytest.log` 43 passed, `hash-harness.log` 49 entries match, and `prose.log` 0 violations. `mutant-logs/M16`, `M17` and `M18` each fail exactly one test. Every `mutant-restore.txt` hash is e2de7aa4, the current worker `document.rs`.

The writer's four departures:

- **D1, a third A21 fixture.** Accepted. As pass 1 noted, the original two fixtures place the missing bindings in the same spot whether or not the last declaration is cut, so they cannot catch the fault. The writer-order fixture can, and M16 fails only its BOM leg.
- **S2, the run strip covers Word `r` elements only.** Accepted for drawings. The writer itself emits `xmlns:wp`, `xmlns:a` and `xmlns:pic` on `wp:inline`, `a:graphic` and `pic:pic`, and the fix keeps them, so the story editor matches the writer there. It does not match for runs that hold retained foreign content (S1).
- **HLD 04, "other declarations below that start tag are untouched".** Accepted. Once runs are stripped, the plan's unqualified wording would be false.
- **`fx320_item_declarations` counts p, tbl, sdt and r of any prefix and in any position.** Accepted, with N2.

## Defects

None.

## Smells

### S1, the run strip removes declarations the writer itself writes on retained runs, so a pict paragraph's bytes depend on edit order
`crates/rdocx/src/document.rs:16658` (the run strip), against `docs/hld/04-opc-and-packaging.md:424-427`

On a model save, the writer writes every root binding a retained run's content uses as a declaration on the run itself (the outside finding below). The story editor's run strip removes that declaration, because the part scope already binds the prefix. So whichever of the two comes last decides the saved bytes.

Observed on the fix. Main root `w`, `r` and `v`, with one paragraph holding a text run and a `w:pict` run. `edit_story_paragraph` adds a run, and `add_paragraph("tail")` appends a paragraph. The two edits commute on the model.

| Order | Saved main part | The `w:pict` run |
|---|---|---|
| Story edit, then `add_paragraph` | 740 bytes, 97c33722 | `<w:r xmlns:v="urn:schemas-microsoft-com:vml">` |
| `add_paragraph`, then story edit | 700 bytes, 9cb061e4 | `<w:r>` |

`add_story_bookmark` in place of the edit gives 777 bytes bd21494e against 737 bytes 6079ff49, the same difference. The base also differs by order on these inputs (740 against 1082 bytes), so this is not a regression. But the HLD 04 clause "so the story saves the bytes the writer saves for an equal model" is false for runs holding `w:pict`, `w:object`, VML group, legacy control or foreign child content. The A20 legs avoid it only because their pict paragraph is never placed.

Suggested fix: fix the writer's retained-run declarations under the F-ID the INT registers for the outside finding, and make the HLD clause depend on it. Or qualify the clause for retained-run content until then. A leg like the one above, both orders, should pin it once the writer is fixed.

### S2, the guard against rebinding inside the fragment has no discriminating test
`crates/rdocx/src/document.rs:16715`

The run strip removes a declaration only when it equals both the parent's binding and the scope in force inside the fragment (`&& inherited.get(prefix) == Some(namespace)`). That second condition is the "unless an element between them binds the prefix to another URI" rule in the function's doc comment.

Observed: a mutant that drops it (export `document.rs` sha256 7f64e194) passes all F-X320 lib tests and the pins (6 passed). Run through the 17-fragment check above, the mutant changes the expanded names in 3 fragments:

- In `<w:hyperlink xmlns:x="urn:other"><w:r xmlns:x="urn:x"><x:a/>`, `x:a` moves to `urn:other`.
- In `<w:hyperlink xmlns:w="urn:o"><w:r xmlns:w="{W}"/>`, the run leaves the Word namespace.
- In `<foo xmlns=""><r xmlns="{W}"/>`, the run loses its namespace.

The fix keeps all three equal. No A-leg places a fragment that rebinds a prefix inside itself.

Suggested fix: add a direct-call leg beside `fx320_writer_root_declarations_follow_the_writer_order` (`:59925`) that pins `strip_inherited_fragment_declarations` output on those three fragments, the way A21 calls `declare_writer_root_bindings`.

## Nitpicks

- `docs/hld/04-opc-and-packaging.md:434` and `:2240`, the edited paragraphs are not reflowed. They leave the short lines "on the order of edits. Same-owner moves retain" and "destination already holds. The closure" between full-width lines.
- `crates/rdocx/src/document.rs:58855`, `fx320_item_declarations` matches the local name `r` in any namespace, so it would also count declarations on `m:r` and `a:r`, where the writer emits its own bindings. None of the current legs hit that. Matching the Word namespace would keep future legs from counting writer output as a fault.

## Outside finding, the writer's retained-run declarations

Minimal reproducer. A main part `<w:document xmlns:w="{W}" xmlns:v="urn:schemas-microsoft-com:vml"><w:body><w:p><w:r><w:pict><v:shape/></w:pict></w:r></w:p><w:sectPr/></w:body></w:document>`, opened from a package, then `add_paragraph("added")` and `to_bytes`. The saved run reads `<w:r xmlns:v="urn:schemas-microsoft-com:vml"><w:pict><v:shape/></w:pict></w:r>`, though the saved root binds `v`. An open and save without a model edit writes no declaration.

The base 615790ca and the fix save identical bytes for every shape tried. Each shape sits under a root that binds the prefixes involved, and each is saved after `add_paragraph`:

| Retained run content | Declarations written on the run |
|---|---|
| `w:pict` with `v:shape` | `xmlns:v` |
| `w:pict` with `v:rect o:spid` | `xmlns:v`, `xmlns:o` |
| `w:pict` with `v:group` holding `v:rect` | `xmlns:v` |
| `w:object` with `v:shape` and `o:OLEObject` | `xmlns:v`, `xmlns:o` |
| `w:object` with `v:shape` and a legacy `w:control r:id` | `xmlns:v` (not `r`, a writer root binding) |
| foreign child `x:mark` before `w:t` | `xmlns:x` |
| `w14:foo` child | `xmlns:w14` |
| `w:pict` run inside a paragraph-level `w:sdt` | none, the control stays raw |
| plain text run | none |

So the writer declares, on a retained run, each non-writer-root binding its content uses, even when the root already binds it. This is the producer side of S1.

## Not found

- **correctness**: the run strip's scope stack pushes only for elements with declarations and pops only for those, the top-level test is an empty stack, and Word runs are identified by expanded name. `with_writer_root_guarantee` keeps `or_insert`, and all four sites call it (`:16462`, `:17202`, `:52869`, `:52875`). `declare_writer_root_bindings` now adds the displacement (`:16551`), and the A21 BOM legs pass on all three fixtures.
- **contract**: every INT clarification item is implemented. D1 has a BOM leg and M16, S1 a paired leg and M17, S2 an `ns0` caption leg and M18, N1 a single pass, N2 one helper, and N3 the widened counter. A9c is unchanged at 1189834a. Its native Word open is still pending in the F-X322 session and was not available to this pass.
- **composition with F-X329**: F-X329 adds no splice, closure or story publication to `document.rs` (`git diff 4c046584 615790ca`). Its 70-leg test passes on the fix.
- **panics**: `expect("fragment namespace scope")` pops a stack that starts non-empty and is popped only after a matching push. quick-xml refuses a mismatched end tag before that point.
- **ooxml**: child order is unchanged, and every probed save reopened with no unresolved prefix.
- **structure**: one new private helper, `with_writer_root_guarantee`, with four callers today. No new trait, generic, flag, module or file.
- **prose**: the HLD sentences carry no em dash or prose semicolon, apart from the reflow nitpick.
