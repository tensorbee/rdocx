# F-X329, all aspects, pass 4

**Reviewed**: the uncommitted worker diff in `rdocx-s961-f-x329-claude`, branch `work/f-x329-claude`, claim Base 87e1958c. The same 6 files as pass 3. `git diff 87e1958c` in the worker hashes to sha256 01309f34aeb2a3daefaa34247a40b52473365c2effc6b3f4ee9284e9f2955ea4.

File hashes in the worker:

| File | sha256 prefix | Against pass 3 |
|---|---|---|
| `crates/rdocx/src/field.rs` | 1a57d36f | equal |
| `crates/rdocx/src/template.rs` | 614b5f96 | equal |
| `crates/rdocx/src/document.rs` | 5b8af2cb | equal |
| `crates/rdocx/tests/integration_test.rs` | a7e7bc87 | equal |
| `docs/hld/10-bindings-spec.md` | 0f9ddd12 | equal |
| `docs/hld/04-opc-and-packaging.md` | b318a124 | changed |

Split by file, the pass 4 diff's hunks for the five unchanged files are byte-identical to those in the custody `pass3/F-X329-impl.diff` (66e987f1). Only the HLD 04 hunk differs. The worker status shows only the 6 files. The contract adds the INT clarification for pass 3, at canonical e1dac60d.

**Verdict**: 0 defects, 0 smells, 0 nitpicks

Line numbers below are in the worker tree with the diff applied.

## How this pass ran

No build was needed, because no source or test file moved. The pass:

- confirmed the hashes and the per-file hunk comparison above
- read the reworded HLD 04 paragraph at `docs/hld/04-opc-and-packaging.md:2210-2224`
- compared it with the removal code at `crates/rdocx/src/template.rs:3116-3130`, with `crates/rdocx/src/document.rs:53216-53255` including the image cleanup call at `:53254`, and with `remove_unreachable_image_parts` at `document.rs:45620-45667`
- compared it with the pass 3 ruling
- ran `python3 scripts/prose_check.py` on the changed HLD file, which reported 0 violations

The behavioural evidence for the unchanged code is pass 3's GREEN, RED, probes and recorded mutants, which this pass consumes.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

## Not found

- **Pass 3 S1** is closed. The sentence now reads "After expansion, every header or footer that the range copies replaced, and every copy such as the outer copy of a nested range, is removed once no section names it ...". Its closing clause is now "So neither a replaced template part nor a copy keeps raw template tags in the saved package". That promises only what `template.rs:3119-3130` removes: `copy_parts` and `copied_stories` that are not in `named`. It no longer covers a related header that no section names, the pass 3 O3 shape now registered as F-X341.
- **Pass 3 nitpick** is closed. The sentence names "its relationships and any image that no remaining relationship reaches", which is what `remove_unnamed_template_story` does through `remove_unreachable_image_parts` at `document.rs:53254`.
- **Image cleanup exception**: that helper also keeps an unreached image part whose name is preserved from the loaded package (`document.rs:45641`). In this flow it is not observable. A removed template part is always one the range copies replaced, so its copies reference the same reused image. Pass 3's Y2 and the P14 picture and logo-only `loop-only` legs saved the image as still reached, with clean integrity.
- **Ruling conformance**: the paragraph matches the e1dac60d clarification, which asks for the replaced-parts-and-copies scope, the narrowed closing clause and the image removal. The rest of the paragraph is unchanged from pass 3: the sharing rule, the shared identity allocator and the drawing-id reservation.
- **Unchanged files**: no hunk in `field.rs`, `template.rs`, `document.rs`, `integration_test.rs` or HLD 10 moved since pass 3.
- **prose**: `prose_check.py` reports 0 violations on HLD 04. No em-dash or prose semicolon appears in the paragraph.
