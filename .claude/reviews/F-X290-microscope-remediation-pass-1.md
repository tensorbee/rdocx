# F-X290, remediation (body baseline rule withdrawal), pass 1

**Reviewed**: the uncommitted working tree of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x290-claude`, branch `work/f-x290-claude`, HEAD and Base `bdcdcfd2`. 8 files, +18 and -573. `git diff` is byte identical to the frozen `F-X290-body-rule-withdrawal.patch` (both sha256 `5a63935f50c513fd07e76ab5793ee0b18cfe997200d03ae523e1459038babdd7`, `cmp` equal). Aspects: correctness, contract, panics, ooxml, tests, structure.
**Verdict**: 0 defects, 0 smells, 5 nitpicks

## Contract read

- `.claude/plans/F-X290-design.md` at canonical `8d2ae2b5`. I read "Equal-total body-distribution stage adoption" and its subsections, "Singleton script-stage adoption" S1 to S6, "Hash harness exact declaration" with its cause and cardinality, "Body baseline rule withdrawal, 2026-11-12" and the clarification paragraph added by `2b1cb9d1`.
- `docs/sprints/CURRENT_SPRINT.md` lines 284 to 292, "Canonical failure attribution and remediation routing" and "F-X290 remediation transfer".
- Q-S961-INT-31 as recorded there. Only the body baseline rule is withdrawn. The pair permission, the singleton script producer, the Native permission resolver, the transfer guard and the singleton cache role stay. The clarification also removes the reflow hook, the body cache key bit and its producer parameter, and the three tests that asserted only the rule's activation.

## Defects

None.

## Smells

None.

## Nitpicks

- `crates/rdocx/src/document.rs:58417`, `issue290_single_body_document(kern: Option<f64>, ...)`. The only `None` caller was the removed body test. All 13 remaining callers pass `Some`, so the `None` arm of `set_kern_value(kern)` at `:58430` is no longer exercised by any caller.
- `crates/rdocx-layout/src/engine.rs:26883` and `:27015`, the local is still named `source_permissions` (plural) but now holds one `bool`, the singleton role. Assertions are unchanged, see challenge 4.
- `docs/hld/03-architecture.md:249`, "Detached and unclassified consumers cannot infer body role from equal text." The sentence survives from the withdrawn paragraph. That paragraph no longer defines a body role, so the sentence now leans on the singleton paragraph that follows it.
- `docs/hld/12-testing-strategy.md:3366` to `:3368` says "the existing Word line-height regressions" and lists "the footer line sharing the body ascent". That third control is `engine::tests::issue424_columns_vertical_alignment_and_line_numbers_use_effective_band` in rdocx-layout. It is not in `word_line_height_regressions`. The description is accurate but the grouping is loose.
- `crates/rdocx-layout/src/convert.rs:369` to `:372`, the hhea version and length arm of `static_word_face`. Its only remaining production consumer is `singleton_script_sizes` (`convert.rs:397`), which reads OS/2 superscript fields and never hhea. Keeping the arm is correct under Q-S961-INT-31, because removing it would widen the kept singleton domain. Record only, no action in this remediation.

## Challenge results

### 1. Only the body rule is gone, and every kept part still has its call sites

- **Removed set equals F-X290 additions.** Every line the patch removes from code was added by the behaviour commit `78a3c9dc`, compared as a per-file line multiset. Five lines did not match exactly. All five are inside the removed tests and were reformatted later by the `Arc::make_mut` and `.as_ref()` refactor. No pre-F-X290 line is removed.
- **No surviving body-rule lines.** I swept surviving `78a3c9dc` additions for hhea, `lrTb`, text direction, frame, bidi, ascent, descent and body terms. Every hit belongs to the singleton producer (`restore_singleton_script_mark` at `convert.rs:423`, the mark checks near `engine.rs:13481`), to `singleton_script_section`, or to the kept tests.
- **`static_word_face`** (`convert.rs:336`) is intact and reached from `singleton_script_sizes` (`convert.rs:397`). That function is called at `engine.rs:13369`. Its gate test `issue290_static_metric_gate_declines_unknown_versions_and_selected_variation` (`convert.rs:526`) is kept and passes in `r2-kept-2`.
- **Singleton producer and cache role.**
  - `ParagraphCacheKey.allow_singleton_script` (`engine.rs:3409`) is still compared at `:6522` and built at `:6588`.
  - The body traversal still computes it at `:4837` and passes it at `:4849`.
  - `layout_body_paragraph` forwards it on the uncached path (`:6492`) and the cached path (`:6563`).
  - `measure_content` computes it at `:4354` and passes it at `:4370` into `layout_paragraph_with_grid`, which forwards it at `:11536`.
- **Positional alignment.** The producer signature at `engine.rs:11651` now ends `doc_grid, in_table_cell, allow_singleton_script`. I checked all six call sites. The table cell caller at `:11628` passes `true, false`, which is in_table true and singleton false. The source and direction callers at `:11552` and `:11589` pass `false, false`. Both body paths pass `false, allow_singleton_script`. None of the bools shifted.
- **Pair permission, Native resolver and transfer guard.** `set_word_open_type_pair_permission` has 19 references and `take_if_compatible_with_word_pair_permission` has 8. `word_open_type_pair_permission` in rdocx has 16. The `optional_pair_*` family in `font.rs` is untouched by the patch. The four `font::tests::issue290_*` and the permission tests in engine and document pass in `r2-kept-*`.
- **Reflow.** `paginator.rs` at `:5107` to `:5143` now matches its pre-F-X290 shape. `word_paint` is still used for `rich_layout` and annotation origins, so dropping the hook leaves no unused binding. `grid_line_pitch_pt` is still consumed at `engine.rs:13327`, `:13475` and `:13528`.

### 2. The removal is complete

- No `body_distribution`, `redistribute_body_lines`, `allow_equal_total`, `body_metric_source` or "equal total" identifier remains in `crates/`.
- No stale code comment remains. The searches for "source role", "uniform face", "pitch bits" and "ordinary body" found only unrelated text and the singleton "direct-body role" messages.
- No orphaned helper is left. `issue290_single_body_document` and `issue290_positioned_text` still have 14 references each, `ttf-parser` is still used 31 times in rdocx, and `LineItem`, `LayoutLine` and `FontManager` are still used in `convert.rs`.
- HLD 04 and 10, the other F-X290 HLD targets, carry no body-rule text. AS_BUILT has no F-X290 entry.
- The only leftovers are the wording nitpicks above.

### 3. The three removed tests

- `engine::tests::issue290_body_distribution_preserves_pitch_bits_and_declines_whole_mixed_paragraph` asserted the `allow_equal_total_body_distribution` paint flag and the accept and decline behaviour of `redistribute_body_lines`. It covered nothing else.
- `paginator::tests::issue290_reflow_rechecks_body_distribution_without_changing_line_pitch` compared reflow with and without the body flag. It covered only the hook.
- `document::tests::issue290_equal_total_body_uses_selected_face_distribution` asserted the hhea split baseline. Its side assertions are still covered elsewhere:
  - XML unchanged after layout is covered at `document.rs:58522`, `:58602` and `:58925`.
  - The Carlito Word tuple 1950/550/0 is covered by the `font.rs:4776` table.
  - The selected Carlito face bytes are covered by the singleton tests through `issue290_script_observation`.
- No kept behaviour lost its only test.

### 4. Cache-limit tests

- `paragraph_relayout_cache_enforces_the_reflow_byte_ceiling` (`engine.rs:26846`) and `paragraph_relayout_cache_counts_fixed_storage_in_owned_keys` (`:26988`) change only the key literal and the tuple to `bool`. Their assertions are unchanged: bytes over the ceiling, then an empty cache with zero bytes after publication.
- `paragraph_cache_failure_and_eviction_remain_bounded` (`:26669`) copies `template.key.allow_singleton_script`. Its entry and byte bounds and its FIFO suffix assertions are unchanged.
- The singleton role test at `:17981` builds `current_false_key` without the body bit. Its `!any`, build-count, `ptr_eq` and warm-read assertions still separate the positive singleton block from the current false-role block.
- All four pass in `r2-suite-rdocx-layout-lib`: 435 passed, 0 failed.

### 5. Output parity

- **Body baselines against 53770bd5.**
  - All ten faces in `a_first_line_puts_its_baseline_where_word_draws_it` match the investigator's `53770bd5` `old` values bit for bit (`s961-f290-oracle-1/RESULT.json` against `logs/green-probe-a-first-line.log`). Calibri and Carlito are both 45.703125, against 46.59375 under the rule.
  - That probe ran on the v1 source. The final source differs from v1 only by the dead cache bit and its parameter, and the unprobed `r2-4-regression` passes the same test.
  - The ungated mutant (`mutant.diff`) fails Calibri at 46.59375 and the Arial 12 mark at 27.0224609375. So the restored regressions do reject the rule's return.
  - Outside the kept pair and singleton domains, the source argument closes "every body paragraph". The only body-line writer F-X290 added outside those domains was `redistribute_body_lines`, and it is gone. Inside those domains the output differs from `53770bd5` by design.
- **Hash harness.**
  - `logs/r2-hash.log` reports "hash_harness: 49 entries match", exit 0, run against the final source. All 9 source sha256 values in RUNS.json equal the current worktree files.
  - `scripts/hash_baseline.json` is unmodified in the worktree and byte identical to `53770bd5`.
  - The harness discriminates this rule: the plan's declaration records 20 of 49 keys moving with the rule on the same samples, and all 49 equal to `53770bd5` with the rule disabled at entry.
  - The result is genuine.
- **Golden pixels.**
  - `logs/r2-golden.log` reports pdftoppm 26.01.0, the pinned version, and "7 page-one pixel buffers match at 150 DPI", exit 0.
  - `scripts/golden_pixel_manifest.json` is byte identical to `53770bd5`, and the declaration recorded 6 of 7 buffers moving under the rule.
  - The result is genuine.

### 6. HLD 03, 08 and 12

- **HLD 03, `docs/hld/03-architecture.md:246` to `:249`.** The text is accurate: generic Word restoration in initial layout and reflow, no hhea redistribution, singleton role only in cache keys. The heading "Word shaping permission and physical body context" (`:235`) is kept. F-X300 plan line 20 cites it.
- **HLD 08, `docs/hld/08-rendering-spec.md:1036` to `:1039`.** The text is accurate. The 0.10 pt and 0.79 pt figures match the oracle's 0.096875 and 0.79375. The heading "Finite Word compatibility shaping and body metrics" (`:1021`) is kept. The F-X300 citation "Cache candidate order, offsets and restart authority" sits outside the diff.
- **HLD 12, `docs/hld/12-testing-strategy.md:3366` to `:3369`.** The text is accurate apart from the grouping nitpick. The heading "Finite Word compatibility metric qualification" (`:3351`) is kept.
- `prose_check.py` reports 0 violations on all three files and on the worker tree. `git diff --check` is clean.

## Evidence notes

- RED is genuine: 11 of 11 failed at Base on an isolated export (`logs/red-results.txt`). GREEN is 11 of 11 on the final source (`logs/r2-results.txt`, split 1+1+4+5 across the four binaries). The test files are unmodified, so no expectation changed.
- The kept set passes 19 of 19 on the final source (`logs/r2-kept-results.txt`).
- Also on the final source: fmt passed, three-crate strict Clippy passed, and `oxml-layout --no-default-features` passed 156.
- `rdocx --lib` passed 1207 with 1 failure, `comparison::tests::issue430_body_reference_split_keeps_unique_ids_and_exact_surrounding_payload`. That test is attributed to F-X287 in CURRENT_SPRINT line 286.
- The full `integration_test` and `regression_test` binaries ran only on v1 (`broad2-*`), with only the known 7 non-F-X290 failures. The full union on the final source belongs to `/verify`. The v1 to final delta changes no output.

## Not found

- **correctness**: nothing. The argument order is verified at all six producer call sites.
- **contract**: nothing. The removal matches Q-S961-INT-31 and the `2b1cb9d1` clarification, and no kept part was touched.
- **panics**: nothing. The diff only deletes code and adds no indexing, `unwrap` or arithmetic.
- **ooxml**: not applicable. No parser, serialiser or XML ordering is touched.
- **tests**: nothing beyond the naming nitpicks. The restored regressions reject the reinstated rule, per the mutant.
- **structure**: nothing. No new construct, and the change shrinks a parameter list.
