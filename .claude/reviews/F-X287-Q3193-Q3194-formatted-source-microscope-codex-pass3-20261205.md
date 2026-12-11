# F287 Q3193/Q3194 formatted source microscope, pass 3

Review phase ENDED. Defects: 0. Smells: 0. Nitpicks: 0.

## Reviewed source

The actual allowed repair-tree `crates/rdocx/src/comparison.rs` is byte-identical to candidate2 `comparison.FORMATTED.rs`, 3,071,201 bytes, SHA-256 `f69f9042ec0f1a21bced57c1f3373ec3cc8de5bc97bb75ff307e9d56c11374b5`. The working diff names only this file. The preceding approved candidate was `4cac27299f0b1fd3a1a13662a66ed9d716f7cd24410f8556265b491abb92047e`.

I inspected the whole formatting delta. It changes wrapping, trailing commas and one expression closure to an equivalent braced closure. A whole-file token comparison, preserving literal and comment bytes, is identical after accounting for that single closure brace pair and whitespace/trailing commas. The closure remains a single `format!` expression with the same input literal and result. See candidate2 `comparison.FORMATTED.rs:45739`.

The V1-only admission remains `topology.is_some()` on the new paragraph-enclosed revision alternative. The existing direct-Run branch remains independent and first. Actual paragraph, revision, Run and reference matching remain strict. The current-site validation and unselected-current rebind proof retain their complete predicates and evaluation order. See candidate2 `comparison.FORMATTED.rs:5903`, `:5911`, `:6300` and `:6938`. The pass1 and pass2 source assessments remain applicable, including ordinary, detached and foreign source boundaries, atomic refusals and existing work accounting. No Source capability, registry or synthetic revision is introduced by formatting.

The four genuine legacy near-twin attempts remain inside the malformed whole case, alongside the V1 malformed-shape refusals. They retain actual legacy-name parsing, public accept/reject failure and immediate package-byte equality. The positive, partial-selection/unselected-rebind and shared-reference controls are unchanged in meaning. See candidate2 `comparison.FORMATTED.rs:45670`, `:45736`, `:45834` and `:45899`.

## Actual RED and GREEN scope

The old qualified source run has the intended semantic positive failure, exit 101, and compatibility whole-case pass, exit 0. The positive reports one failed test and the exact reference-only refusal. The compatibility case reports one passed test and none ignored. The source restoration receipt identifies original `512e25a968d96f06681d767df86c770efa95bd8dafba481230d01ce514148192` and clean state. See `Q3193-QUALIFICATION-PREPARATION1/ACTUAL-OLD-RED-RUN1/END.json:1`, `SEMANTIC-RED.stdout:2`, `SEMANTIC-RED.stderr`, `COMPATIBILITY.stdout:2` and `SOURCE-RESTORED.json:1`.

For the formatted candidate, `FIXED-LOCAL-RUN1/FORMAT.RAW-CHILD-END.json:1`, `TEST-BUILD.RAW-CHILD-END.json:1` and `CATALOGUE.RAW-CHILD-END.json:1` each record exit 0. The actual Cargo test artifact is the rdocx library test executable from the repair tree, with source SHA matching the formatted file. Its durable copy and executable digest are recorded, not inferred from a filename. See `FIXED-LOCAL-RUN1/TEST-BUILD.ARTIFACT.json:1`.

I checked all twelve exact selectors occur once in the actual catalogue. Each corresponding request uses that same executable, `--exact`, `--nocapture` and `--test-threads=1`. All twelve actual waited child receipts record exit 0 and all twelve raw stdout summaries independently report one passed, zero failed, zero ignored. The first four are the added whole cases, followed by eight existing ordinary-domain, owner, atomicity and prior-result controls. See `FIXED-LOCAL-RUN1/CASE-01.REQUEST.json:1` through `CASE-12.REQUEST.json:1`, their `RAW-CHILD-END.json:1` receipts, and each `CASE-01.stdout:5` through `CASE-12.stdout:5`. This is 12 actual affected passes, not an exhaustive F287 or sprint acceptance claim.

## Remaining scope

This pass did not execute a build, formatter, test, CLI or Word action. CLI build and actual Word-saved vendor resolution outcomes are separate from the twelve library-case receipts and are not credited here. Existing sole-plan and HLD amendment adoption, Word/SDK applicability, broader marker lifetime obligations and final integrated gates remain the coordinator's separate closure work. No new defect, smell or nitpick was found in the reviewed formatted source or bounded RED/GREEN evidence.
