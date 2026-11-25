# F-X389, Controls5 qualification, pass 1

**Reviewer**: Codex INT, independent of the F389 test author.

**Verdict**: 1 test-contract defect, 0 smells, 0 nitpicks. No new production defect is established by this pass.

## Scope and identity

Read the source and runtime HANDOVER records. Authenticated all eight ordinary source members of F-X389-controls5-source-20261125, manifest5dc6a482aa267347e173b88b71ed2ef80d749ca7fcd55e3ec7c3cb16cd999a3c, and all twenty ordinary runtime members of F-X389-controls5-runtime1-20261125, manifest2120de7446a47e91453def2c83af3b7a3c91490ce36e7f499227ecad34b74522, under the active worker scratch directory. Read the complete inserted bodies and the bounded existing regression reference. No compiler, helper, executable or retired path was accessed by this reviewer.

The actual CHECK and fresh LIB/catalogue complete with exit0. The individual policy body completes both formatting and whitespace cases with exit0. The separate complete-Field body fails at its first public comparison after actual Begin/End, Whole, carriage validation and both pre-saves. The loss case and destination assertions are unvisited. Those facts provide no passing complete-carrier credit. They also do not locate the cause of its acceptance failure. The reference regression saves and reparses its inputs before comparison, while this new body compares the live pre-saved inputs using another package helper. Neither complete input equality nor an identical historical execution is established.

## Defects

### D1, ignored-formatting control omits literal paragraph-mark properties

Frozen source fixed.rs:40760 gives the original paragraph a bold mark and the edited paragraph an italic mark. At fixed.rs:40817-40823, the resolved formatting leg asserts only right alignment. Its subsequent comparison at fixed.rs:40826 retains ignore_formatting, so it cannot reject a wrong retained bold or missing italic paragraph mark. F389 design:79 requires the existing ignored-formatting projection and an independent raw property-source observation. A writer that selects right alignment but publishes the old mark can pass this test.

Add literal saved/reopened assertions for the final-owner paragraph mark, including italic present and original bold absent on both independently resolved destinations. Keep the actual differing inputs, five revisions, literal text, alignment, effective-policy comparisons and edited-input stability. This is a test coverage repair, not permission to change ignore-formatting product policy. Record the actual result after adding the assertions.

## Smells

None found.

## Nitpicks

None found.

## Limits and return

The whitespace case explicitly asserts original double spaces on both outputs and the appropriate literal body destination, plus five revisions and repeat comparison. Its actual pass remains applicable. The formatting case passed its implemented assertions, with the missing mark observation above still due. The complete-carrier failure requires a separate bounded current-source diagnosis before classification or repair. Q931 already tracks the observed redundant import warning separately. Alias18/F397, other local obligations, mutants, scoped verification and every final sprint rider remain pending. This review is ended and returns control to INT.
