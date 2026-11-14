# F-X320, all aspects, pass 1

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x320-claude`, branch `work/f-x320-claude`, claim Base 4c046584. 6 files, 1412 insertions and 31 deletions: `crates/rdocx/src/document.rs` (1398 lines changed), `crates/rdocx/src/comments.rs` (2), `crates/rdocx/tests/integration_test.rs` (8), `crates/rdocx/tests/regression_test.rs` (12), `crates/rdocx-py/tests/test_core.py` (2) and `docs/hld/04-opc-and-packaging.md` (21). `git diff 4c046584` in the worker hashes to sha256 0c2072669286ab5b1cf0d1b49f5f3b6f7cbee50727761c97bcd9ff9244805df6. The worker HEAD is 4c046584 and its status shows only those 6 files. The contract is `.claude/plans/F-X320-design.md` revision 5 with its INT approval section.

**Verdict**: 1 defect, 2 smells, 3 nitpicks

Line numbers below are in the worker tree with the diff applied.

## How this pass ran

Three exports under `/private/tmp/s961-f320-mic1-*`, each made by `git archive 4c046584`, each with its own target. The fix export had the worker diff applied with `git apply`, and every one of the 6 files then compared equal to the worker tree with `cmp`. The base export had no diff. The mutant export was a copy of the fix export with one edit. Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. Throwaway probe modules were appended to `document.rs` in the exports as lib tests. All exports and targets were removed with `rm -r` afterwards.

Recorded results, from runs in this pass:

- On the fix: `fx320_story_editor_writes_only_needed_namespace_declarations`, `fx320_writer_root_declarations_follow_the_writer_order`, `fx286_related_checked_reference_keeps_literal_cell_source`, `issue437_qualified_foreign_extension_keeps_opaque_source_scope` and `comments::tests::word_comment_candidate_is_bound_to_recorded_sha`, 5 passed. The last one regenerates the F-148 candidate from the implemented source and hashes it to 1189834a. Every custody copy of `fx320-word-comment-candidate.docx` hashes to 1189834a, the F-X322 session copy `s961-f322-design-1/extras-fixtures/` included.
- Namespace probes on the fix, every saved part scanned for unresolved element, attribute and `mc` token prefixes. A header whose root binds Word as the default namespace, one that binds it as `ns0`, and one whose root binds `w` to a foreign URI. Five routes each: `edit_story_paragraph`, `insert_content`, `try_replace_text_at`, `add_picture_to_story` and `insert_html_fragment`. Each saved header was reopened and edited a second time. Nothing was unresolved in 30 saves. Each placed item kept exactly the bindings its position lacks, for example `<w:p xmlns:w=...>` in the `ns0` and foreign-`w` headers and none of `xmlns`. Nothing accumulated on the second edit.
- A main root binding Word as `ns0`, four routes in every ordered pair. Nothing was unresolved, and every saved part was re-rooted by the writer to `w`. The pairs that differ differ only in the order of appended content.
- A cell under a table that rebinds `wp` to a foreign URI, with a picture inserted: `wp:inline` and `wp:extent` resolve to the WordprocessingDrawing namespace. A cell under a table that rebinds `r`: the hyperlink route self-declares `r` on `w:hyperlink`. So a mutant of the `or_insert` merge to `insert` has no observable effect through these routes, and it is not reported.
- A text box picture saved, reopened and followed by a body picture saves the same main part, 2346 bytes, as both edits in one session on the producer-order fixture.
- The writer's whole-binary outcome files were compared directly. `base-integration-full.outcomes` and `fixed-integration-full.outcomes` are identical (600 lines, the same 2 export failures). The `regression` pair is identical (2540 lines). `fixed-lib-full.log` reads 1217 passed, 0 failed. `red.log` fails the new test and the three pins. `red-a9d-a20.log` passes A9d and `body_and_text_box_assets_do_not_depend_on_operation_order` on the predecessor. `python-pytest.log` reads 43 passed, A9 included. The 10 `f295` failures in `python-growth-base.log` and `python-growth-fixed.log` are the same set, so the writer's second deviation holds. The first deviation, named constants in `WRITER_ROOT_BINDINGS`, matches the plan's Approach 5 text, and the probes saw the canonical URIs. `clippy.log` finishes clean and `fmt.log` is empty.
- The writer's kill sets in `mutant-kill-sets.txt` agree with C1 to C14. Each named mutant kills only the legs of its own route.

## Defects

### D1, a BOM-prefixed main part gets its root bindings out of writer order
`crates/rdocx/src/document.rs:16522`

`declare_writer_root_bindings` takes the root end from `reader.buffer_position()`. quick-xml skips a leading UTF-8 BOM without counting it, which is why `story_namespace_frames_at` adds `story_xml_source_displacement(xml)` at `:15432`. Here nothing adds it, so `root_end` is 3 bytes short. The root tag sliced at `:16553` loses its last 3 bytes, `root_declarations` drops the truncated last declaration, and a missing binding of higher writer rank than that declaration lands before it.

Observed on the fix. The same input with and without a BOM, a root binding `w` then `r`, a body using `mc` and `wp`:

| Input | Root after `declare_writer_root_bindings` |
|---|---|
| No BOM | `w`, `r`, `mc`, `wp` |
| BOM | `w`, `mc`, `wp`, `r` |

End to end, a BOM main part with root `w`, `r` and a body picture saves `<w:document xmlns:w=... xmlns:wp=... xmlns:r=...>`. The writer emits `r` before `wp`. The predecessor leaves this root unchanged. That breaks the Q-F320-8 placement rule, A21's property that a root already in writer order gets the root the writer emits, and the HLD 04 sentence at `docs/hld/04-opc-and-packaging.md:429-432`. A later re-root still gives one result whatever the edit order, so names stay resolved and the order property holds. Only the single-placement save is wrong. BOM-prefixed parts come from common .NET writers.

Suggested fix: add `story_xml_source_displacement(xml)` to `reader.buffer_position()` at `:16522`, and add a BOM leg to `fx320_writer_root_declarations_follow_the_writer_order` (`:59676`).

## Smells

### S1, the paired branch of the scoped replacement strip has no discriminating test
`crates/rdocx/src/document.rs:52804`

Approach 3 strips each paired edit in `replace_scoped_candidate`. A11 exercises only the single branch (`:52812`). A9d now accepts the cut paragraph with or without `xmlns:w` (`crates/rdocx/tests/regression_test.rs:405732`) and passes on the predecessor (`red-a9d-a20.log`).

Observed: a mutant that splices `edit.raw` unstripped at `:52804-52805` (export `document.rs` sha256 ccd6dd6d) passes all 5 F-X320 lib tests and the pins. A text box paragraph in `mc:AlternateContent` edited with `try_replace_text_at` saves 2790 bytes with two `<w:p xmlns` under the mutant, against 2648 bytes with none on the fix. Nothing in the gate would notice that branch regressing.

Suggested fix: add an A11 paired leg in `fx320_story_editor_writes_only_needed_namespace_declarations` (`:58887`), a text box paragraph replaced with `try_replace_text_at`, pinned by bytes and `item-xmlns 0`.

### S2, retained runs in a placed paragraph keep a redundant declaration of a root binding
`crates/rdocx/src/document.rs:16627` (the strip touches top-level start tags only), surfaced through `anchor_story_range` (`:34460`)

Reproduced at the coordinator's request, from the F-X334 contract review. Main root binding Word only as `ns0`, two caption paragraphs each holding a complex `SEQ Figure` field. `add_story_bookmark` on `direct_body_item_location(0)`, run 0, then saved, reopened, and the same on item 1:

| Tree | After item 0 | After item 1 |
|---|---|---|
| Fix | 5 `<ns0:r xmlns:ns0=...>`, 1605 bytes | 10, 2035 bytes |
| Base | 5, plus a `<w:p xmlns:mc ... xmlns:ns0=...>`, 1980 bytes | 10, plus that paragraph, 2410 bytes |
| Fix, the same document under a `w` root | 0 | 0 |

The saved root already binds `xmlns:ns0` to the Word namespace, and the untouched caption saves `<ns0:r>` with no declaration. So each declaration is redundant, and the edit introduces it. F-X320 removes the paragraph-level declarations and leaves the 5 run-level ones per edited paragraph.

This falls outside F-X320's acceptance criteria. The approved rule leaves declarations below a placed top-level start tag untouched. A10's fixture is P1, whose runs are modeled `w:` runs, and the counter `fx320_part` inspects only `<w:p`, `<w:tbl` and `<w:sdt` start tags (`:58730`). It does contradict the new HLD 04 clause "so the story saves the bytes the writer saves for an equal model" (`docs/hld/04-opc-and-packaging.md:426-427`) for this input.

Suggested fix: route it to F-X334 or a new F-ID that strips a descendant declaration repeating its in-scope binding in serialized retained runs, with this reproducer as its leg. Qualify the HLD clause to top-level start tags until then.

## Nitpicks

- `crates/rdocx/src/document.rs:16666`, `strip_inherited_fragment_declarations` copies the whole remaining tail once per top-level root, so it is quadratic in the root count. Measured in a debug build: 21 ms, 58 ms, 242 ms and 678 ms for 1000, 2000, 4000 and 8000 paragraphs, under 0.1% of a 4000-paragraph `import_fragment` (206 s). Collect the stripped pieces front to back into a new buffer instead.
- `crates/rdocx/src/document.rs:16445`, `:17132`, `:52801` and `:52809` repeat the same `writer_root_guarantee` merge into a parent scope. One private helper returning the placement parent scope would keep the four sites from drifting.
- `crates/rdocx/src/document.rs:58730`, `fx320_part` counts only start tags that begin with the item name followed by `xmlns`. It misses a declaration after another attribute and every run-level declaration, which is why S2 is invisible to the gate. The sha256 pin still catches byte changes on the legs that exist.

## Not found

- **correctness**: the scanner split keeps `story_namespace_scope_at` unchanged in result. Every guarantee-stripping publisher (`insert_story_fragment`'s six callers, `insert_story_run_staged`, `anchor_story_range`, `replace_story_content`, `bind_building_block_placeholder`, `replace_scoped_candidate`) publishes through the unscoped `set_story_source_xml`, where `declare_writer_root_bindings` runs. `template_require_cell_paragraph` passes a closed cell fragment, so its guarantee is empty. No unresolved prefix on any route or root shape probed, default namespaces, non-`w` Word prefixes and a foreign `w` included.
- **contract**: Approach 1 to 5 and the inventory dispositions are implemented as written. A1 to A21 hold on the fix at the plan's bytes. A9c's native Word open is pending in the F-X322 session, as the plan states, and was not available to this pass.
- **panics**: the new `expect` calls pop a scope stack that is never empty. Slicing in `root_declarations` and `declare_writer_root_bindings` is bounds-checked by `get` or by a root start tag that begins with `<`.
- **ooxml**: child order is unchanged, since only start-tag declarations move. `mc:Ignorable` and `Requires` tokens still resolve (A6, the A20 `mc` legs, and the probes).
- **structure**: no new trait, generic, feature flag, module or file. Three private functions and one constant, as the plan approved.
- **prose**: the two HLD 04 sentences match the plan's HLD impact text, apart from the qualification S2 asks for.
