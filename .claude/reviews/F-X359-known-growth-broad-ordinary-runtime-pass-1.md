# F-X359 known-growth broad ordinary runtime, pass 1

Independent runtime/evidence review of Root's 13-member broad-run packet after the ended clean map-source review. Verdict: 0 defects, 0 smells, 0 nitpicks. The retained evidence supports the actual post-edit original broad regression GREEN only. No broad pre-edit RED or full F359 acceptance is established.

Root supplied fresh report preflight484459. I authored neither the F359 production repair, the reviewed empty-map change nor these executions. Only this review report is written. No source/plan edit, compiler/test/candidate invocation, old helper, process probe, Git or remote action occurred.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Producer, artifact and input authentication

Direct SHA-256 and byte-length checks authenticate all 13 members of `.claude/scratch/F-X359-ordinary-broad-run-20261120/MANIFEST.json:2`, including raw compile JSON/stdout/stderr, saved executable and input inventory. All seven members of the unchanged map-preparation packet also authenticate. The broad SOURCE-INPUTS inventory is byte-identical to the map-prepared inventory, and all 5567 listed current private inputs match their hashes. Current regression_test.rs is byte-identical to retained regression-prepared.rs, SHA-256 `6bccb618fb624f45bc58605244238744e82e30c77df4110bf25298fe0bd6319c`.

The recorded normal Cargo invocation uses explicit private manifest and target, locked/offline/jobs2, pinned toolchain PATH, stack8388608 and opt1, with canonical cwd. See broad `compile-command.json:2`. The raw compile stream has one selected regression_test compiler artifact at `compile.jsonl:238`, fresh=false, and final build-finished success=true at `:239`. It contains zero compiler-message diagnostics. `compile.stderr:1` reports the same private crate and successful test-profile completion. Recorded compiler session50466 exit0 is at `RESULTS.json:3` and the selected artifact is retained in compile-result.json.

The saved executable SHA-256 is `8f1453eb47d16e4a2cce4bba55c670ae042e2e3257e0c93bb88166009ec25528`. Hashing the current Cargo-selected target executable gives that same value. Thus this review identifies the actual nonfresh built artifact and its saved copy, rather than assuming a stale artifact from only a command exit. No executable was run by this reviewer.

## Discovery and actual body outcome

`discovery.stdout:1` contains exactly generated_content_in_marked_parts_keeps_physical_offsets_and_source_bytes, followed by one test and zero benchmarks. Discovery stderr is empty. `RESULTS.json:9` records positive exact count1, session53547 and exit0. The body stdout starts with running1test and the same original selector at `body.stdout:2-3`, so this is not an adjacent focused body mistaken for broad coverage.

The actual body result at `body.stdout:1283` is one passed, zero failed, zero ignored and2583filtered out, in10.94reported seconds. Body stderr is empty. `RESULTS.json:16` records actual body session92265 exit0 and its terminal chunk. The recorded duration is a harness observation, not a performance qualification or new benchmark.

## Exact expected-vector and repeat-byte correspondence

The original source body is current private `crates/rdocx/tests/regression_test.rs:420653`. Its retained EXPECTED_PLAIN and EXPECTED_MARKED strings start at `:421738` and `:422375`. I extracted both complete raw-string constants and compared them with the actual stdout section between its PLAIN/MARKED VECTOR markers and BYTE DECOMPOSITION. They match exactly, including all part/namespace/prefix rows and the expected final newline. Each mode contains50LEGrows, for100actual first-mode rows overall. This is an independently checked byte comparison of the complete retained vectors, not an inference from the final passed count.

The original first-mode vector/line-count checks remain at `regression_test.rs:423019-423057`. The actual decomposition row is `[497, 52, 37]` at `body.stdout:1278`, agreeing with the unchanged source prefix/byte-decomposition checks at `regression_test.rs:423059-423093`. No first-mode constant, original leg or prefix/namespace check was repinned in the reviewed map change.

For repeats, the body reopens each actual first package, invokes its existing TOC/TOF/bibliography operation, checks exact XML/rels part membership and compares every repeated part's complete bytes with its first saved bytes. See `regression_test.rs:423095-423131`. Only unequal bytes enter repeat_deltas, so an equal-length byte difference would still add a zero-valued key. The empty typed expected map at `:423142` therefore rejects any repeat byte difference, rather than merely requiring zero net growth. Same admitted result and586comparisons per mode remain checked at `:423132-423141`, with mismatches accumulated into the final assertion at `:423148`.

Actual raw output is `F343 REUPDATE plain parts=586 deltas={}` at `body.stdout:1279` and `F343 REUPDATE marked parts=586 deltas={}` at `:1280`. These rows, exact source assertions and the passed original body jointly support full repeated-part byte stability for this bounded corpus on this artifact. It is not a claim that first-generation package bytes are a new baseline or that every F359 state is covered.

## Scope and selection conclusion

The seven-member map packet preserves the original two67exceptions and the exact one-block replacement/inverse. The independently clean source review is `.claude/reviews/F-X359-known-growth-map-ordinary-source-pass-1.md:7`. The current source retains that exact correction and all first vectors and final checks. This body supplies the separately required actual broad GREEN after that correction. The earlier four-input runtime remains a different packet and is not relabeled broad evidence.

No broad pre-edit execution is present or claimed in the handover. There is no new production change, expected-output repin, baseline recording, formal status change or feature completion. The sole F359 plan remains draft and its compiled mutation/restoration, source-role/resource, scoped/HLD/formal and final integrated acceptance debt remains. The review finds no evidence or outcome defect in adopting this finite affected-regression result. Source and compiler/test selection remain with Root. This review ends here.
