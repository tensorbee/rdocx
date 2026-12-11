# F-X364, code microscope, pass 2

**Reviewer**: Codex /root/contract_337, independent of INT's test-only remediation.
**Reviewed**: narrow Q94/A1 continuation in frozen work/f-x364-codex, Base/HEAD f1f9cf4ad0dd349eaebae77510d080d03d46b49d. Actual Native document78edd7bd28d40565d85ed44673f4743b3b4bbce401f1e40c0acc3d2b4c7b73ca. Current worker plan2db752b0b0ced2c91dd2e93d7d5b01941841814c2b79fb5f93ba0547f02a5f95.
**Verdict**: 0 defects, 0 smells, 0 nitpicks. Pass1 S1 is resolved.

Audit-only. Only this report is written. No source, test, plan, HLD, status, Cargo, temporary file, target, preparation or commit changes. F357 normal design ended before this separate review phase. No approval, LOCAL integration or final acceptance is supplied by this report.

## Defects

None. 0 defects.

## Smells

None. 0 smells.

## Nitpicks

None. 0 nitpicks.

## S1 closure and acceptance

Approved A1 at .claude/plans/F-X364-design.md:83 requires the actual registered772byte accepted reproducer and only its leading signature. The new existing-module assertion at crates/rdocx/src/document.rs:109051 contains the complete literal. Independently extracted its raw bytes from the committed-intent source: length772, SHA2561f94b7feecaa4cbe5e088d04d0d8c6c71fb63d868a203067801547fdeaf3c1c7. Prepending only EFBBBF gives d3d92c3a0d6bd939751af3d5a80c2ad5693775ff81f91cfdfb974dbf97c6597a. These exactly match the accepted inputs, not a replacement smaller fixture.

The assertion independently locates both literal tables and their cells/paragraphs/runs from the original bytes. It checks all eight actual whole-owner ranges against those physical positions, including first marked table94..418 versus plain91..415, complete opening/closing slices and owner order. Actual namespace discovery is invoked before the range assertion, so original-producer marker truncation is reached and logged independently rather than inferred from an early assertion. Actual replay must succeed and equal the full original input byte-for-byte, including signature. The replayed parsed model must equal the plain input model. The test neither patches bytes nor uses a second shifted producer as the expected oracle.

Actual successful marker discovery yields Ok(0) for this fixture. That is a valid observed empty retained-marker collection, not a claim that a nonempty marker was restored. The real discovery reader still visits the complete modeled-owner slices: the original marked producer demonstrably returns tag-not-closed before the repair. Existing discovery/replay/opaque tests retain the separate nonempty-owner and actual mutation coverage.

## Exact source and evidence applicability

Authenticated the original81file manifest bd44a75817626c6eca982bc8d242cd8f410f0d3788bede25e08978e259ba6b57 and all81entries. Independently authenticated remediation-1/MANIFEST.json b36753906b80552077a763adabb51942f52b3aa3802f4c6bc0c83f5bd57569bb and all22entries, including actual saved binaries, source images, build/execution logs and static receipts.

All4998current tracked-input hashes match d000e5a2e3bf97bb717229b91ba751877f3660e088e56c2bae3724fc3e6bd524. All358current compile inputs match1ad48a36fd96c8f41b743b60272decc3bcc25d4ca3d552abcf3e38763400a181. Rechecked the4998hashes after independent replay, zero differences. The worker guidance, workflow and microscope adapter/command match canonical.

The entire previously reviewed4482144byte Native document5632a3b190578d1f88b436029683cabfd9fdc7d33e646191d64075b0afc73606 is an exact prefix of the current document. The sole source addition is4220bytes containing the fifth assertion. Thus the reviewed three-line producer, earlier four tests and all preceding product/consumer code are byte-identical. The saved original-producer variant differs from current source only in reversal of those three displacement lines. Independently extracted its complete modeled_owner_piece_spans function and compared it with the actual claim-Base Git function: exact equality.

Pass1 report04fa213872f1dc2166764b78a9cc796f8b3636b3bc91d0c26a63f08570044cba remains unchanged. Its production/consumer/Source inspection and six precise mutants plus155affected controls remain applicable at that exact unchanged source/assertion boundary. They are not relabeled as executions of the new complete358input manifest. The current five-test result is a separate actual observation. No unaffected broad campaign is repeated or invented.

## Independent immutable execution

Matched successful Cargo compiler-artifact records, profiles/features, executed paths, before/after source maps and actual logs to both new receipts. Each recorded build succeeded before the asserting test outcome. Manifest/cwd are the formal worker, target is its exclusive existing target, Cargo is locked/offline/jobs2, with TESTopt1/debug assertions/overflow checks. No semantic RED is credited to the preserved initial substring-count setup guard, which stopped before Cargo and changed no production.

Independently replayed only the retained immutable binaries below, stdout/stderr captured in memory, worker cwd and RUST_MIN_STACK8388608. No Cargo, new files or target writes were used. Each executable hash is unchanged before/after.

| Artifact and selected assertion | Actual independent child result |
|---|---|
| a1-original-producer-unit9d604f6563ac1e15692445f8d03cac4b6b17755b3838e6e81ece51cbfdc32319, exact fifth test |101,0passed/1failed. Plain control succeeds. Marked owner positions remain logical and actual marker discovery reports truncated tag. The independent physical-range assertion fails semantically. |
| a1-fixed-five-unit48995850225c4de4f857670c8f157e2af8dccae90ed334c8baf1f5ad8b580455, fx364_ group |0,5passed/0failed/0ignored. Exact plain and marked eight-owner ranges, actual discovery/replay and all original four tests pass. |

Authenticated refreshed current-source all-target check, strict all-target/all-feature Clippy, fmt, prose,26adapters and diff-check logs, all actual0. Their log hashes and unchanged-input guards match SCOPED-RESULTS.json. No inherited private lint waiver or full workspace/binding/oracle qualification is inferred.

## Not found and handback

The exact accepted reproducer now discharges the sole pass1 evidence gap. No additional correctness, contract, panic/bounds, namespace/XML preservation, Source authority, child/frame/rebase consumer, structure, test applicability or provenance finding was found. No outside finding is introduced. The unchanged product's physical child entry/exit and once-only relative/part rebasing conclusions remain as audited in pass1.

This ends the independent pass and returns sole worker ownership through INT. Preparation, reviewed integration, genuine LOCAL policy/ancestor checks and consumer interaction remain the integrator's subsequent workflow. Historical private72composition remains separate from the formal five assertions and applicable155controls. Final Source/resource/binding/Python/CLI/schema/native/Word/hash49/CI/three-host/RSS/risk/sprint acceptance remains pending. No remediation or status decision is performed inside this review.
