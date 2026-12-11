# F-X294 host-monitor preflight pass 1

## Verdict and scope

One defect, zero smells and zero nitpicks in the monitor. Zero findings in the independently checked actual fixture/data join. The monitor is not ready to launch until the completed-child raw-stream receipt ordering is corrected. No host admission, monitor, product import, factory, timing, compiler or native action was executed here.

Reviewed both complete frozen reports, actual join data, monitor source and delta against the retained reviewed F284 source. Root separately authenticates transport/configuration and controls execution. This reviewer wrote only this report after Root granted its canonical write lease.

## D1, interrupted/final-check error paths omit complete raw-stream receipt metadata

`/private/tmp/rdocx-s961-f294-host-monitor-preparation-1/reviewed_host_monitor_f294.py:89`

The wait-finally persists argv, timestamps and actual child exit before the final observer/source guards. That closes the exit-order requirement. However, stdout/stderr paths and SHA-256 values are attached only at line 98, after final observation, final source guard and PROCESS_WATCH persistence.

An interrupted wait records the interruption and owned-group termination result, then re-raises at line 87. Its finally runs, but control never reaches line 98. That path therefore leaves an ACTUAL_CONTROLLER_RECEIPT without raw-stream paths/hashes. An exception writing the final PROCESS_WATCH at line 96 can also skip line 98 after the actual child completed. This is a source-proved custody gap, not an observed I/O failure, missing raw file or lost child exit. Raw bytes are already directed to the owned stdout/stderr files at line 60 and remain available. Their complete receipt binding is what is missing on these paths.

Complete the actual child receipt, including raw stdout/stderr paths and hashes, in the wait-finally before fallible final observation/source checks. Flush the owned handles as needed before hashing. Keep the actual exit, interruption record, original failed receipts and invalid-window disposition. Do not fabricate an exit on launch failure or weaken the owned-process-group restriction. A failed attempt to persist receipt data must not become successful window evidence. No new product child or numerical campaign is required to make this source correction.

## Actual fixture/data assessment

Timing-data root is `/private/tmp/rdocx-s961-f294-timing-admission-preparation-1`.

Independently authenticated all five declared members and all 36 fixed actual receipt/ZIP paths. Read all 12 subject/row receipts and all 24 ZIPs using stdlib file/ZIP/XML access, without a product parser. The original and edited paragraph texts match the exact indexed reporter strings, sizes 400/1000 and dense/every-tenth changes. Each receipt is preparation-only, recording-complete, error-free and has zero prior compare calls. Original package hashes agree with the live-factory capture. Actual member hashes, complete document XML, zero initial physical insertions/deletions and ordered text match the retained facts.

Per-row AST identity agrees across 0164, M and current for all four rows. M and current have identical complete member bytes. Legacy differs only in docProps/app.xml, with identical document.xml. That version difference remains disclosed rather than erased by substituting shared input. The 800/200 expected new revision counts describe future compares, not revisions already produced by these factories.

Eight factories are actual new controller children. Four M fixtures retain their historical F284 driver/context/source identities and are reused only through the reviewed explicit historical branch. They are not relabeled as new F294 executions. The actual factory COMPLETE/RESULTS and join remain separately pinned by ACTUAL_FIXTURE_ADMISSION. Fixture equality proves neither native/schema acceptance nor a future timing result.

## Other monitor and protocol assessment

The pending configuration refuses launch while Root_timing_lease_admitted is false at `reviewed_host_monitor_f294.py:26`. It requires the actual eight-new/four-reused fixture admission and each fixed input at lines 31-39. Three consecutive fresh compiler-free observations are required at lines 40-49, with one-second sampling and a bounded no-measurement outcome. Old pause or host observations do not admit this window.

Only after that observation does the monitor create new true-quiet context copies and a separately hashed runtime admission at lines 50-57. Original false contexts and pending template stay unchanged. The exact P3 controller still supplies 48 fresh public calls in the prescribed alternating orders, with fresh model construction and its original full public clock. No hidden getter, edited serialization, warmup, timeout budget or performance threshold is added by the monitor.

The live watch retains one-second observations and partial persistence within the same exception boundary at lines 65-75. Contamination or observation/persistence error signals only the process group created by this monitor with start_new_session. Root interruption at lines 78-87 records the condition, terminates only that owned group, waits, and escalates within that group on the existing timeout. No compiler PID or external process group is targeted. The interrupted window is explicitly invalid. These source facts preserve the prior M1/M2 intent but do not supply actual signal/fault test results.

Normal successful validity at line 100 requires actual controller exit zero, no observed watch error/contamination and a timing COMPLETE reporting exactly 48 actual and required children with outer exit zero. Existing controller semantics still require complete observations and preserve all raw samples. An initial quiet observation alone is not full-window validity. D1 concerns complete raw receipt metadata on error paths, not the normal 48-child membership or a new claimed contamination event.

## Pins and final limits

Timing-data manifest SHA-256 is `27a571dca8a6878b8e025ce44bb9337a046aaf4e3f009a9d12390adfe0d71926`. Actual fixture join is `8894c372915a0bfb7c84ba606f7e3cd95c712318b540155d0a5828a3d620d704`. Actual fixture admission is `f07096c513a59712e517c0748eec1a078381de8edb7e676397208db988303186`. Pending timing template is `786e4d9c7de9f48139c019fc8ded78c1cb01cfa4fb19272a59832bba1070e2de`.

Monitor manifest SHA-256 is `463236028249be0a14138d9f755c6683a21372f697b0cf34e5d2391003a044a8`. All six declared members independently match their hash and byte length. Monitor source is `3dbe7db61537e554423d2787145ab4ff0576215cf22886319b1ae0772db2194a`. Its retained prior reviewed source is `1a78718e58e2fa45492d626674ec200c7f69dce35371ec4e11e7651b4fcdb1f3`. No previous review is rewritten or promoted into execution of this adaptation.

The selected current benchmark subject remains its authenticated initial-diagnosis source prefix/artifact, not a newly integrated F290 artifact or final-source qualification. Root's current integration work does not silently change this frozen subject identity. Future final-source qualification and any causal production repair retain their own source/artifact obligations.

Correctness/contract: D1, zero additional findings. Panics/error paths: D1, zero additional findings. OOXML/Source: zero findings in this bounded data scope. Tests/evidence: zero additional findings, with actual factories separate from unperformed host/timing observation. Structure: zero findings. Smells: zero. Nitpicks: zero.

No monitor launch, quiet proof, deciding sample or 48-call window has occurred for this preparation. Root must consume remediation, grant a separate timing lease and observe actual host state before launch. All adverse/invalid windows and errors must remain retained. No causal reduction, final numerical/native/schema/typing/package/archive/WASM/hash/pixel/full-union acceptance, story completion or Issue446 closure follows. This review ends on write and returns the canonical lease to Root.
