# F-X297, implementation-callers-io, pass 2

**Reviewed**: uncommitted working diff in `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x297-codex` (branch `work/f-x297-codex`, Base and HEAD `44d5c373ff1b2d1a4db605055349be20a6aaa6fb`). 18 files, 14 Rust and 4 HLD, 1855 insertions and 671 deletions. Worker map `/private/tmp/s961-f297-hld-completion-1/CURRENT_SOURCE.json` SHA-256 computed here as `a446be5cbbeb850f18d1dbd656c48b99d3782ace3fe9ce2af9322960b18af6bb`. All 4636 members were rehashed against the live worker with zero mismatches, including all 18 changed paths. Within scope this pass read the Native staging chain and the four receipt sites in `crates/rdocx/src/document.rs`, all 11 mechanical Native files, the four parsers and writers, the locked quick-xml writer and the predecessor receipts.
**Reviewer**: claude independent microscope subagent (continuation of an incomplete pass 1 by a different reviewer)
**Scope**: remaining items 1, 2, 5
**Verdict**: 0 defects, 0 smells, 2 nitpicks

Approved plan read in full at `.claude/plans/F-X297-design.md`, together with progress, the implementation packet HANDOFF, REPORT, COMPLETE_CALLER_CLOSURE, MECHANICAL_CALLER_ROSTER, NONPARTICIPANT_CALLERS_ONLY.patch and the incomplete pass 1. Pass 1's partial reading was not adopted. Every statement below was re-derived from source or raw files during this pass. No cargo, rustc, rustfmt, product code, test binary or controller was run. Nothing outside this file was written.

## Defects

None found in scope.

## Smells

None found in scope.

## Nitpicks

- `crates/rdocx/src/document.rs:29901`, the hit, miss-clear, constructor, store and compare policy is written out four times with only the slot, parser and model changing (`:29901`, `:29946`, `:30024`, `:30129`). Any later receipt policy change needs four identical edits. Taste only. The copies agree today.
- `crates/rdocx/src/document.rs:29933`, `source.expect("a successful parse has a real source")` (also `:29980`, `:30059`, `:30167`) restates an invariant that the preceding `source.and_then` closure already holds. It is unreachable, so it is not a panic finding. Returning the source with the parse would remove it.

## Not found

### Item 1, complete caller audit

An independent enumerator, separate from the packet's tool, scanned every tracked `crates/**/*.rs` for call expressions of `saved_package`, `staged_current_output`, `prepare_staged_output`, `prepare_staged_package`, `prepare_staged_package_in`, `flush_to_package` and `flush_to_package_in`. It excluded `rpptx`, whose three `saved_package` calls belong to an unrelated PresentationML type, and also excluded definitions and comment lines.

- HEAD `44d5c373` has 192 expressions, the predecessor-stub source (`before/`, Native `bfe9423c`) has 196 and the current worker has 202. The (path, line, method) sets equal COMPLETE_CALLER_CLOSURE `before` and `after` exactly, and every argument string matches per site, with zero mismatches.
- Before to after alignment per file: 185 of the 196 baseline sites change only by appending `None`. The other 11 are all in `crates/rdocx/src/document.rs`. Four are the shipping `saves_as` offers at `:28262`, `:28266`, `:28271` and `:28275`. Seven are the receipt transports at `:28439`, `:28451`, `:28608`, `:28721`, `:28723`, `:28747` and `:29832`, each forwarding the incoming `read_receipts` parameter. Six sites are inserted, all inside `#[cfg(test)] mod tests` (`:55530` to `:90589`). Four of them (`:89832`, `:89855`, `:89903`, `:89917`) pass a test-local `Some(&mut receipts)` and two (`:89852`, `:89914`) are `None` reference flushes.
- `SavePartReadReceipts` is constructed only at `:28259` in `saves_as` and in tests at `:89765` and `:89902`. No binding, WASM or other crate can reach the `pub(crate)` staging functions. The five binding `saves_as` callers (`crates/rdocx-py/src/document.rs:1904`, `:11673`, `:12369`, `:12393` and the test at `:20520`) keep the unchanged public signature.
- Template and scoped routes pass `None`: `prepare_staged_template_package` at `:28617`, `template_programs_scoped` at `:50375` and the template replacement flush at `:50614`. The ordinary `to_bytes` at `:28457` and `save` at `:28241` pass `None`.
- The independent debug reference in `saves_as` at `:28290` calls `to_bytes` on `clone_for_debug_reference` copies, which reach `staged_current_output(None)` at `:28457`. Its text is unchanged from the predecessor. The four disabled-reference test calls in `fx297_reference_save_order` (`:89583` onward) pass `None`.
- `saves_as` changed only by adding the receipt argument (diffed against predecessor). Self preparation and reread or ZIP still run before other's because the method receiver is evaluated before the argument. The early `?` still returns self's first error before other is prepared.
- The 11 mechanical files: `git diff` of bibliography, building_block, comments, comparison, content_control, embedded, field, flat_opc, redaction, revision and template equals NONPARTICIPANT_CALLERS_ONLY.patch line for line, 74 changed line pairs in total. Every pair inspected is a pure `()` to `(None)` or a trailing `, None` insertion.

### Item 2, four parser and writer source proof

- Lookup equivalence: `OpcPackage::get_part_shared` (`crates/oxml-opc/src/package.rs:917`) uses the same `deterministic_part_key` as `get_part` (`:911`), so a miss always reaches the same bytes the old code parsed.
- Hit predicate (`crates/rdocx/src/document.rs:29908`, `:29955`, `:30034`, `:30142`): it needs the exact lookup spelling plus `Arc::ptr_eq` against a strong `Arc` held in the slot. The held count rules out reuse of a freed allocation. A changed spelling for the same allocation misses, which is the conservative direction.
- Strict clearing: on a miss the slot is set to `None` before the constructor (`:29921`, `:29968`, `:30047`, `:30155`). A missing source or a failed parse leaves it `None`. No negative cache exists.
- Full model comparison: every path compares the complete retained or fresh parse with the complete current model using derived `PartialEq`, as `!=` against `Some(model)`. That matches the predecessor expression exactly, including `None != Some(model)` on absence or failure.
- Parser purity: the four constructors (`crates/rdocx-oxml/src/settings.rs:711`, `crates/rdocx-oxml/src/web_settings.rs:85`, `crates/rdocx-oxml/src/comments_extended.rs:40`, `crates/oxml-core/src/custom_properties.rs:59`) read only their byte slice. These four files have no thread-local or atomic state. The only `document.rs` thread-locals that `settings.rs` could reach through `CT_SectPr` are debug or test observation cells. None of these parsers feeds `note_staging_work` or the Word part parse ledgers, so a skipped parse changes no product state and no other ledger.
- commentsExtended: the conditional `comments.to_xml()` still runs before `ensure_part_relationship_checked` at `:30070`. That call runs on hit and miss alike, with its original error mapping. The receipt grants no relationship authority.
- Custom properties: `CustomProperties::to_xml` is evaluated unconditionally at `:30129` to `:30133`, before `reserve_custom_properties_bundle` at `:30135` and before any receipt access, on hit and on miss. The key is the reservation result, which returns the existing name unchanged (`reserve_package_properties_bundle`).
- NaN: `CustomPropertyValue` derives `PartialEq` only (`crates/oxml-core/src/custom_properties.rs:20`), and `parse_r8` maps `NaN` to `f64::NAN`. A hit compares the retained parse with the current model through the same `PartialEq`, so a NaN-bearing model stays unequal and the writer output is installed exactly as in the old path.
- Vec-writer exclusion, independently judged: the worker `Cargo.lock` pins quick-xml `0.41.0` with checksum `e660451e…3ec1`, which equals the SHA-256 of `~/.cargo/registry/cache/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0.crate`. In that source, `Writer::write_event` (`src/writer.rs:261`) returns only the results of `write_wrapped` or `write`, and both delegate solely to the inner writer's `write_all` (`:306` to `:325`). `Writer::new` sets no indent, and `BytesStart::push_attribute`, `BytesText::new` and `BytesDecl::new` are infallible constructors. `to_xml` (`crates/oxml-core/src/custom_properties.rs:144`), `write_property` (`:382`), `write_value` (`:396`, including the `Raw` arm's direct `write_all`) and `write_text` (`:427`) have no other `?` source and no validation branch. The packet's narrow static exclusion is accepted on this evidence. The packet's line citations are within a few lines of the real ones.

### Item 5, predecessor RED receipts

- In `/private/tmp/s961-f297-missing6-continuation-4/predecessor-1`, the COMPLETE, CLASSIFICATION and RESULTS rows were read. The raw stdout and stderr SHA-256 of the producer, the list and all six cases match RESULTS. Each case ran one exact test name with `--exact`. Each stdout shows `0 passed. 1 failed. 0 ignored` (punctuation adapted). The case binaries still hash to `75b869d3…` (Native) and `004d3010…` (binding).
- Four receipt cases (slots 2, 3, 0, 1): each stderr prints `F297_RECEIPT_SEMANTIC_READY slot=N ordinary=2 reference=2 debug=2` and then panics at `crates/rdocx/src/document.rs:89577` with the intended message and `left: 2, right: 1`. In the predecessor Native (`bfe9423c`, equal to continuation-4's map entry), line 89577 is that exact work assertion. It follows the marker, and the marker follows the semantic assertions: equal result, clone row, reread not ZIP, real debug reference, same source `Arc`, unchanged model and entries, and reopened text. These are genuine semantic-before-work REDs. Current source keeps every predecessor assertion. The diff adds only a hit-count assertion before the work assertion (current `:89745`).
- Owned-cell case: stderr shows five `F297_OWNED_CELL_SEMANTIC_READY property=P callback=2 local_false=1` lines, then `F297_OWNED_CELL_ALL_FIVE_SEMANTIC_READY`, then a panic at binding `crates/rdocx-py/src/document.rs:20426` with the intended message, `2` against `1`. In the predecessor binding (`a6d49422`) line 20426 is that assertion. It follows the Native Some plus publisher false, text, scope, `saves_as`, bytes and reopen checks. The function is byte-identical in current source, with the assertion now at `:20532`.
- Body-key case: stderr shows `F297_BODY_KEY_SEMANTIC_READY full=7 piece=7 native_physical_negative=true`, then a panic at binding `:20571` with the intended message. The left value carries physical Body fingerprints and the right carries fingerprint `0`. The marker follows the strict Native stale rejection of the relative key and the reopen checks. The function is byte-identical in current source, with the assertion now at `:20677`.
- Binding artifact applicability: `004d3010` was built from continuation-3 map `d0ce9959`. That map differs from `f0fb134f` only in Native `document.rs`, and the only delta is the clone-unit assertion inside `#[cfg(test)] mod tests`, which is never compiled into the binding's `rdocx` dependency. Reuse is sound.
- Reused positive controls (`ADMISSION.json` `reused_positive3` pointing to continuation-3): raw hashes match FAILURE.json rows for PIDs 33432, 33448 and 33464, all exit 0 with `1 passed` and their markers present (`F297_FALLBACK_SEMANTIC_READY`, `F297_CARRY_RESET_SEMANTIC_READY`, `F297_DECLINE_REFUSAL_SEMANTIC_READY`).
- Earlier failures are distinct and not credited:
  - The original formatter write failed with `Operation not permitted` (`/private/tmp/rdocx-s961-f297-predecessor-preparation-1/predecessor-1/owner-format.stderr`).
  - Continuation-2's CHECK failed to compile with E0599 `to_str` under abi3 at binding line 20457 (`iteration-check.stderr`).
  - Continuation-3 case-3 (PID 33479) panicked at Native 89541 on `both real staging clones remain` (`[8, 8, 0, 0]` against `[2, 2, 0, 0]`), before any semantic marker. It is classified `setup_premise_or_other_failure`.

### Aspects

- correctness, contract, panics, ooxml and structure were applied to the code above. The only results are the two nitpicks. No serialization, child order, prefix or preserved subtree changed in the four writers. No new trait, generic, module, file, flag or public signature was introduced in this scope.

## Not completed

- Items 3, 4 and 6 of pass 1's remaining list (24 owned-return phases, the Body-key consumer roster, and the acceptance or GREEN cohort) are outside this pass and remain open. No whole-feature verdict follows from this file.
- `rust-src` is not installed for the pinned 1.97.1 toolchain, so std's `impl Write for Vec<u8>` (extend, then `Ok`) was not read from pinned source. The exclusion relies on that well-known std behaviour plus the quick-xml source inspected above.
- No test was compiled or run. The four receipt miss, current-model and NaN controls and the hit-count assertion are unexecuted on current source. `/private/tmp/s961-f297-current-green-1` contains only a controller script and no results.
