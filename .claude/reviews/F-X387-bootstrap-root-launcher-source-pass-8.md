# F-X387 Caller8 bootstrap root launcher source, pass 8

## Verdict and independence

Defects: 1. Smells: 0. Nitpicks: 0.

The current receipt writers do not implement their declared receipt path qualification. They can qualify and close the original descriptor while its intended published name refers to a different file. This report is not clean caller source, grammar, initial IO, bootstrap, resource or product approval.

I authored none of Caller8 or its author metadata. I read the frozen packet handover first, followed by the separate author handover, protocol, contract and all three complete current programs. I assessed the full callers, finalizers, templates, static inputs, current pair and disposition bindings, all 26 sensitivity rows, ownership matrix, whole-source transformations and preserved history. Only this assigned report was written. Other operations were read-only text, JSON, metadata, hashing and whole text comparisons. No candidate parsing, compilation, import, function, fixture, control, observer, probe or candidate process execution occurred. There were no actual actors, grants, adoptions, Source/Target, Cargo, Git, cleanup or unrelated writes.

P denotes `/private/tmp/s961-f387-bootstrap-root-launcher-proposal8`. A denotes `/private/tmp/s961-f387-caller8-author1`. N denotes `/private/tmp/s961-f387-characterization-controls-proposal21`. S denotes `/private/tmp/s961-f387-characterization-proposal13`. All citations using these abbreviations resolve to those exact frozen paths. P/ROOT-INITIAL-LITERAL.py:510 consumes this current report path. Its source template and contract agree.

## Authenticated source and custody

P/HANDOVER.md matches `f75f96cbf9c842ebfa945c7613bc127074217b98f06829685152280d395b7258`. P/MANIFEST.json matches `21c4fed67fa20f06e096f1505f9dff05ec6ad65588ea3d3b63bfc80fc0b7ef42`. Complete membership and all recorded physical rows match for 7,945 payload files, 254,638,470 bytes and 489 root-inclusive directories. The manifest excludes itself and root. Historical pre-seal root observations are not current Root observations.

A/HANDOVER.md matches `c761b21671451dc0c24815c32b7b500ee5e3c0cc5a009f585dd1c05f94a0ee80`. A/MANIFEST.json matches `470f190ef861fc2206e2a4fea0a13d4dc146db32e69627c5495c0b9a74bda91f`. Its complete manifest matches 7,876 payload files, 262,679,227 bytes and 490 root-inclusive directories.

| Complete current program | Bytes | SHA-256 |
|---|---:|---|
| ROOT-INITIAL-LITERAL.py | 59072 | dec9a620a5dd42445a087b2d1fee074ec09d5ec8a628251a0af56c2b1c6e3164 |
| RUNTIME-ENVIRONMENT-OBSERVATION.py.txt | 13306 | 75fa153e0b8be5b747bc2a7134db30db5f3d7d0fd6bf08960930686e46f4a1cd |
| SYNTAX-ONLY-UTILITY8.py.txt | 40505 | 5ca9d23e3cffddf1ce0ad42c1e18e0feaf2e3ff58dd78a5afefb11e45c331a1b |

All 150 current nonnull short path/row references match actual files. All 28 complete before/after pairs and 56 full forward/inverse directions match their recorded rows and independently regenerated whole-text diffs. I independently reconstructed the entire literal and syntax utility from their declared complete source pieces. The observer contains the whole concrete raw-custody primitive exactly once. This was byte/text verification, not candidate parsing.

The complete pre-author preparation copy matches all recorded copy physical rows: 7,860 files, 252,731,371 bytes and 489 root-inclusive directories. Original-before and copied membership agree, with identical bytes, full modes and mtimes and distinct single-link physical identities. Every current nested historical file and directory still matches its original-before physical row. The active handover replacement and root changes are disclosed separately. The recorded metadata copy ended with exit0. Caller3 remains a gap-map/index. The actual historical operative derivation is its whole Caller2 predecessor, not an invented Caller3 literal.

Current full Native21 and Source13 packet memberships and file/directory rows also match their bound manifests and SOURCE-INPUTS catalogs: Native21 has 2,282 payload files and 114 root-inclusive directories, Source13 has 4,408 payload files and 310 root-inclusive directories. Current genuine source reports match their pinned rows, including Source13 report `4424059b` and Native21 report `7c2dd5dc`. Root's actual source-pair disposition `c2127553c3a755359c9d967629b5fe19dbb91b99b52d63215e4ad7793d3c0fa4` binds that exact pair and permits caller source construction only. It grants no actor creation, IO, grammar or candidate execution authority.

## Defect

### D1, receipt publication never qualifies the actual destination leaf

Primary citations:

- P/ROOT-INITIAL-LITERAL.py:333 to351
- P/SYNTAX-ONLY-UTILITY8.py.txt:338 to356
- P/PROTOCOL8.md:35

Both complete write_record implementations create the destination with O_EXCL and O_NOFOLLOW, write through the returned descriptor, fsync it and inspect that descriptor with fstat. They then compute a short content/mode/mtime row, close the descriptor and ancestors, and return success. Neither implementation observes the destination leaf through the retained parent descriptor or compares that leaf's actual identity with the opened receipt. The later close check compares the still-open descriptor with its original identity, not the destination name.

A concrete counterexample is a rename of the newly created receipt to another name in the same directory followed by a replacement at the intended receipt name before the final qualification. The original descriptor remains valid, its identity is unchanged and its link count can remain one. Every current fstat, close and ledger check can therefore succeed while the returned row describes the renamed file rather than the intended published leaf. O_EXCL and O_NOFOLLOW constrain the initial open, not subsequent directory-entry replacement. The secure-root barrier compares device, inode, uid and mode, so the same parent remains admissible after this leaf change.

The literal can consequently emit ADMISSION_COMPLETE or a returned-case receipt row, and the syntax utility can emit SYNTAX_COMPLETE, without establishing their claimed receipt path. A later genuine Root read may reject a differing replacement. That later boundary does not supply the missing writer path qualification or make its current success claim correct. This is a source-level counterexample to the explicit descriptor/path contract, not a claim that a runtime attack or fault campaign ran.

In a separate preserved repair, qualify the actual nofollow leaf against the opened receipt through the retained parent at the declared publication boundary, including the relevant final path observation. Keep original body E before cleanup R/G, actual same-handle close facts, and unknown-owner containment. Do not substitute a path-only row, infer success from a returned close, retry an ambiguous close or weaken current input authentication. Root owns registration and the separate author phase.

## Inspected current boundaries

COMMON has exactly the declared 16 fields, including the complete actual input-row mapping, three packet roots, interpreter profile and source-pair disposition. P/ROOT-INITIAL-LITERAL.py:528 to529 constructs that whole mapping. Lines545 to547 compare the complete adopted actual IO dictionary and its top-level counterparts. Actual argv and ledgers remain separate phase observations. IO never reads syntax adoption or the later bootstrap grant. Those are phase extras reached only after actual IO admission validation.

All current packet readers use the actual current list schema with twelve file fields and nine directory fields. They require complete regular and populated/empty-directory membership, full physical row equality, distinct no-alias directories, manifest identity, pre/post catalogs and separately issued fresh nine-field packet root observations. Historical root times do not qualify current roots. AUTH and RUN use separate secure-root identities. Initial RUN must be empty, and later case output reuse refuses. The 30,000-member, 10,000-directory, 2GiB packet, 64MiB read/receipt and 1MiB terminal limits remain unchanged. No workload or total-memory result follows from those source ceilings.

Concrete descriptor ticket enrollment precedes open. The returned FD remains in a live local before later observation. Raw first error/origin and pending later acquisition precede fallible event publication. Repeated same-object occurrences retain their own origins and phases. Raised or identity-unqualified close becomes UNKNOWN, with one attempted close and no retry. A returned close and a failed subsequent ledger publication remain distinct. Healthy ticket compaction follows complete returned-close ledger publication. Guarded live holds retain owners, descriptors and frames, even when optional diagnostics or waits fail. Attachment and description G remain raw acquisitions, and original rethrow uses the builtin traceback operation. These are explicit descriptor facts, not a global census or demonstrated fault outcome.

Initial admission requires physical stdin main, exact three-item argv, managed executable, RUN cwd, normal-site -I -B, no_site0, optimize0 and bytecode suppression. The observer uses the matching imports/profile with its own one-item stdin argv. Environment observation, private finite process keys, actual version, sys.path and finite startup module source paths are compared and pinned. The observer's environment record supplies no parent-origin, loaded-image, ABI, OS or phase-argv proof. Exact managed interpreter bytes are independently bound by current file rows.

The initial IO path contains no candidate parse, compile, import, exec or call. Its immutable static inputs exclude their own literal, static self-reference, manifest, contract and future caller review. Current own-manifest and fresh root facts are measured later outside the sealed packet. The own source review is a future genuine adoption input. There is no source/static/self-review/manifest hash cycle.

The distinct syntax utility first requires genuine actual IO adoption, receipt, full returned-close ledger including tail, stdout/stderr, terminal tool record and different actual review. It rereads the entire immutable common input mapping and complete packets before actual builtin compile of all four current Native21 programs, with original physical filenames, dont_inherit=True and optimize0. It supplies no candidate execution. Actual syntax result, raw terminal, independent review and Root adoption remain absent. Returned code markers alone do not qualify grammar.

The later bootstrap mode requires actual IO and Native21 syntax adoptions before its finite grant and monitor compilation. It executes the complete cached current monitor with its original filename and calls its actual worker_bootstrap_control_entry without argv or sys.path rewriting. Raw invocation E precedes module/path/resource qualification F. Unknown candidate module or explicit resource ownership holds the live module and owner rather than claiming process-exit cleanup. Current Source13 core/keeper grammar has no producer or adoption here. Historical Source8 grammar and Native21 four-program grammar cannot substitute for it. The pinned before/scripts helper/prose dependency scope is separate. There is no direct-classifier, application, controller-main or wrapper execution mode.

## Qualification limits and handback

Smells: 0. Nitpicks: 0. No finding is created merely for disclosed missing runtime.

All 26 sensitivity IDs and frontiers remain required, with historical wording separately preserved and current outcomes null. The executable sensitivity campaign remains missing. All34 bootstrap IDs,48 outer schedules and3 expected-failed inner variants remain unqualified. Expected inner failures earn no inner Green credit. Native classifier4, required9 and missing retained-writer5 remain distinct. Required45/partial43/missing2, original20 and main11, keeper8, extra3, directory27, custody recipes, full wrappers, new IO, Q277 and current Source13 grammar remain due.

Trusted initial IO, actual profile and descriptor/error ledgers, actual reviews and genuine adoptions remain absent. D1 requires a separate preserved repair and different full source assessment before a clean source result. This report creates no actor or permission for a next phase.

Main readiness/access, fresh Base/HEAD/status, physical assembly, application and external after catalog remain unqualified. ParentMonitor/Q238/observer/OS/ABI/C2, formal providers, F386 LOCAL and ancestry, F387 product Q194/Q195, NativeAll/PythonAll, Word, installed bindings/CLI, unchanged49 baselines, quiet RSS/timing, hosted CI, three-host SemVer, F-X321 and all final sprint gates are unwaived. No historical Source8, Native15 or F375 result becomes current Caller8 evidence.

END with1 defect,0 smells,0 nitpicks. Return the sole report writer lease to Root. No remediation or confirmation pass belongs to this bounded audit.
