# F-X387 Q2082 borrowed diagnostic contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Independent bounded review of `.claude/scratch/F-X387-Q2082-conversion-cause-20261202/HANDOVER.md` and the actual F387 worker source. This approves the proposed diagnostic contract only. It does not approve a producer repair or certify the suspected fldData discrepancy as the observed cause.

## Exact observation seat

In worker `crates/rdocx/src/comparison.rs:12233`, `map_field_conversion_role` selects the actual resolved occurrence by story, owner path and Field slot. Its existing complex-versus-Simple check remains before the diagnostic at `:12249`. The function already clones the actual selected guard and changes only its encoding bit at `:12255`.

The failed condition at `:12257` must remain byte-for-byte unchanged. Its semantic comparison short-circuits both source inventory evaluations when unequal. Add only this statement inside the existing error branch, immediately before the unchanged return at `:12261`:

```rust
#[cfg(test)]
eprintln!("Q2082_CONVERSION_GUARD {:#?}", (input.input_role, &semantic, expected));
```

This prints the already available tuple once when this branch is reached. The immediate existing return prevents a second visit in this invocation. It adds no global once-state or alternate diagnostic selection. It must not evaluate the inventory expressions separately merely to label the mismatch.

## Borrowed Debug availability

`GuardField` already derives `Debug` at worker `crates/rdocx/src/comparison.rs:18835`. `semantic` is its existing owned local and `expected` is the existing borrowed parameter at `:12228`. `FieldSourceOccurrence::input_role` is a `usize` at `:23425`. Formatting the tuple therefore needs neither a new implementation nor a clone, getter or parser. Macro formatting borrows its values and does not move either guard into the output operation.

The relevant strict source and model members already derive `Debug` at `:15938` and `:13725`. Existing custom Debug formatting for retained control owners at `:14170` and `:14179` formats held fields. The published source view at `:253` formats only its existing domain-presence fact. These formatting paths do not call the guarded equality operators, source inventory readers or work-accounting clone implementations.

The observation necessarily writes diagnostic bytes and traverses the retained Debug representation. That is test-only diagnostic work, not new semantic input, producer evidence or a source-accounting operation. Do not claim it preserves test stderr bytes or supplies a new runtime result. The shipping branch has no added statement because the print is excluded without `cfg(test)`.

## Preservation and limits

Preserve the exact short-circuit predicate, existing semantic clone and encoding-bit adjustment, exact Err text and return, metadata installation order and whole original issue425 selector. The existing post-branch writes at worker `crates/rdocx/src/comparison.rs:12265` remain unreachable on this failure. No new inventory evaluation, guard selection, Eq call, parser, read, callback, counter reset, state mutation or fixture change is authorized.

The readback can distinguish available semantic members. If the semantic pair is equal and only inventory differs, this tuple alone will not identify the inventory member. That limitation is deliberate because adding another inventory evaluation would change the proposed observation contract. The current generic error does not isolate either cause. A speculative display-producer correction is outside this review.

A separately reviewed implementation and separately granted fresh build, sole catalogue and original whole-body run remain necessary. No Cargo, runtime, formatter, source, progress, plan or scratch change occurred in this pass. Only this review file was written. Defects: 0. Smells: 0. Nitpicks: 0. END.
