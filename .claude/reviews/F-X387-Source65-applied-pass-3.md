# F-X387, Source65 affected implementation, pass 3

**Reviewed**: Complete one-path Source64 to Source65 increment,171 added and76 removed lines, including the small read guard, durable unavailable disposition, all69 existing immutable reader migrations and the new directed unit. Different reviewer from the author. This is affected Q1908 remediation review, not confirmation of unchanged Source63 scopes.

**Verdict**: 0 defects,0 smells,0 nitpicks.

## Identity and evidence

Read HANDOVER first, complete Source64 remaining finding333eb017c72b55e019864c5459a4fa3cf0e248fbb8475f451cff18a00c81e02a, full changed source/diff, complete consumer census, author preparation history, new test and current owner/merge/Drop paths. All24 members authenticate under manifest1deca4c8a269f6f82ac5519bf1c3b16eb5a44c16e4da1b50e921592bf021e2f9. All7109 actual tracked byte identities and modes match. Exactly comparison.rs changes, with7108 other paths preserved. Current4044887-byte comparison.rs authenticates as81f0ab2f7e64ae03ad2bebbf4de832ac662cd10c9f1d896e2a33fd07125a0b60. Sole canonical1074343-byte plan remains5cf306a9dbdf055f976e7f8261974156e8ecb3dbba8a0d7a3f127becf29c0bb5. Actual ACK precedes the edit.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Q1908 closure and affected assessment

The final unavailable merge branch at crates/rdocx/src/comparison.rs:12183 sets an independent sticky Cell before the private owner/baseline dies. The failed checked-delta branch likewise records its disposition independently. This Cell does not borrow the aggregate RefCell and ordinary aggregate reset assignments cannot clear it. NativeFieldInputRead::Drop remains nonpanicking observation-only reconciliation, with the same actual observation and sole original delta baseline. It does not replace an old product Err or add a read, account, XML buffer or Source allowance.

The existing raw-work producer mutations remain separate from observations. Every existing immutable aggregate read seat uses f387_guard_work_borrow at1353. That helper checks durable unavailability before selecting the healthy Ref and also rejects existing input_read.invalid. The small Option<Ref> guard retains its original healthy borrow. It introduces no allocation or whole aggregate copy for a scalar read. Existing complete snapshots still perform exactly their prior explicit Copy. Unavailable observations dereference the static record at1420, derived from the exact original zero initializer with all four existing validity flags true. Its zero counters are an explicit invalid disposition rather than measured work or valid evidence.

The independent census finds69 original immutable reader expressions, and zero remain in the changed source. All69 replacements preserve their old scalar versus complete-snapshot use. They construct and consume the guard in the original TLS observation expression. No actual migrated consumer retains a guard across a product operation or final owner Drop. An earlier completed snapshot remains historical. Fresh post-failure observations, including those made while the conflicting raw Ref is still held, select the explicit-invalid disposition. The new raw Ref is intentionally limited to the negative unit and is not a qualification reader. The unrelated policy scope borrow is unchanged.

The new unit at47693 obtains a real successful substantive read, verifies its root state, drops the sole remaining receiver under the actual conflicting aggregate Ref, and checks the independent marker plus every validity channel during the borrow, after release and after a legacy aggregate reset. It also discriminates healthy borrowed versus unavailable representation and rejects fabricated insertion through the conflicting Ref. The unit remains UNRUN. Its static assertions directly address the Source64 gap rather than changing an oracle.

Q1907's one-read enrollment Arc shared across both roles, Q1909's inline map/borrowed slice and Source64's normal second-reader/correlation/Held/span/first-capture and zero-delta ownership controls remain intact. No lower43 work schema, recorder, Native loader/model, provider endpoint, old error priority, original source/physical guard or numerical budget changes in this increment.

The preliminary66 count stopped before source write and is correctly superseded by the actual69 census. The preserved prospective enum and its rejected allowance are not in actual product source. The selected guard has substantive borrow/failure-disposition behavior. It is not a forwarding-only wrapper or a new generic framework. No new public API, trait definition, source file or lint suppression is introduced.

## Qualification limits

This closes the affected source finding only. No compiler, formatter or runtime result is claimed. Actual compiler qualification and directed Source63 through Source65 tests remain due under separate grants. Actual F405 contextual provider composition, full44/Q195, complete feature microscope, LOCAL, HLD/API/client/SemVer and final riders remain required. No source/progress fix, compiler, formatter, runtime, controller, process probe, target or held-tree action occurred. Only this report was written. END.
