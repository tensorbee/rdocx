# F-X387 Root single-case controller source, pass 1

## Verdict and scope

Defects: 1. Smells: 0. Nitpicks: 0.

Independent source-only audit of Root-authored runOneOwnedCase2. I authored none of this controller. P denotes `/private/tmp/s961-f387-root-controller-proposal2`. I read its HANDOVER first, the entire operative source and manifest, canonical audit/workflow rules and the actual declared functions.exec/exec_command/write_stdin/notify host interfaces. No controller, fixture, candidate, parser, compiler, import, function, process inspection, signal, cleanup, old B14 actor, Source/Target actor, authority, status or shared-record operation occurred. Only this report was written. A public primary fsync reference was consulted without sending repository data.

## Defects

### D1, newly created journal directory lacks parent-entry persistence before launch

`/private/tmp/s961-f387-root-controller-proposal2/RUN-ONE-OWNED-CASE2.js.txt:12`

`/private/tmp/s961-f387-root-controller-proposal2/RUN-ONE-OWNED-CASE2.js.txt:13`

The initial journal call at line18 always uses create=true. Line12 creates the new journal directory, then line13 fsyncs the record file and the newly created directory itself. It never opens/fsyncs the containing parent directory to persist the new journal directory entry, and supplies no separately qualified platform mechanism establishing that entry's persistence. After the helper returns, line20 can launch the child and later wait records may be acknowledged through the same journal root.

This leaves the new journal pathname outside the stated durable-before-launch contract. A crash/restart persistence claim cannot follow solely from flushing the record and its immediate newly created directory. The parent directory entry locating that directory must also have a persistence basis before launch. Directory-entry persistence is distinct from fsync of the created object's contents/metadata, as documented in the primary [fsync manual](https://www.man7.org/linux/man-pages/man2/fsync.2.html). This is a missing explicit persistence step under the promised contract, not a claim that a Mac crash was observed or a Linux guarantee was experimentally established on this host.

Preserve this nonzero proposal before separately repairing/qualifying the new-directory persistence boundary, or use an independently established durable journal root with a correspondingly explicit contract. Do not infer an already persisted parent link from ordinary directory existence. No repair, fixture or crash test belongs to this review. Root owns Q registration and remediation.

## Authentication and host correspondence

The complete4166-byte operative source matches SHAef1d560370ae005c1e61f5e3628d8cf0e360f68652d2ccde8df0ba21af20ffe0. HANDOVER is1941 bytes, SHA2f12dce78285aa7dddad943fedd94c18d3ecba531bebf1bdd89f81b11799d3ee. Manifest is SHA6daa283d325fcaa529396adbf6bed6d365d8409f8119c3bd5bbc2a639fcc9406. Exact membership is the two declared regular payloads plus the self-excluded manifest. Both payload byte lengths, hashes, modes and nanosecond mtimes match. No additional operative source was substituted.

The source uses actual available tools.exec_command and tools.write_stdin names and their declared request/response fields. It uses the actual notify interface, which emits supplied records immediately. It does not mistake a returned chunk_id for a session_id. The pending branch keeps the actual returned session identity, and waits submit that actual session_id with empty input. max_waits is finite0to10, wait_ms is bounded1000to5000, and zero waits produces pending evidence from an actual nonterminal launch. No promise of an exact wall-clock deadline follows from host scheduling/tool latency.

The supplied spec is a trusted Root input contract, not an authenticated candidate capability. The function checks its issuer/authorization Boolean, private finite journal path and bounded waits before child launch. This source assessment does not approve any particular command, spec, path, actor or grant. Python source construction, JSON payload quoting and shell single-quote escaping were inspected as text. The newline escapes are actual single JavaScript escape sequences, not literal doubled escapes passed to Python. No Python source was compiled or run to establish that observation.

## Sequencing and failure paths

The intended initial permission/request journal completes before launch. A failed initial helper prevents reaching the child launch. A journal tool response must be terminal exit0 with no session_id to qualify completion. A still-running or failed journal tool result causes an error and stops the observing path, rather than authorize a wait or another case.

Once launch returns, the exact request/response is placed in records and emitted before LAUNCH.json is awaited. No candidate wait begins until that journal call returns successfully. On launch-journal failure, the return retains the actual launch response and accumulated records, with UNQUALIFIED_JOURNAL_FAILURE and advance_authorized=false. The defect above concerns whether the helper's persistence steps justify that success contract, not the source order of these calls.

Each actual wait result is appended/emitted and journaled before another wait. A write_stdin API error records its exact request, error text and last actual returned tool identity, attempts one durable error record, then returns without a retry. Missing session identity returns unqualified evidence. Journal failure after a wait preserves its actual response and stops observation. Bounded exhaustion returns PENDING_UNQUALIFIED with the actual last tool identity. A genuine terminal response produces ACTUAL_TERMINAL_UNASSESSED, not semantic or resource acceptance. The final observation journal is attempted once. Its failure retains the existing actual result/records with a journal-failure status.

The function contains no signal, process-group operation, replacement child, timeout-as-semantic-failure, recursive case loop or automatic next-case permission. Normal result explicitly keeps advance_authorized=false, resource_release_qualified=false and semantic_green=false. Error returns likewise prohibit advance and do not assert either qualification. A launch API exception is not converted into an invented launch/session/terminal fact. The producer cannot reconstruct an API response that was never returned or retained. Any later resume must be a separate Root decision using actual persisted identity, not a new launch disguised as continuation.

## Zero categories and unqualified evidence

Smells: 0. Nitpicks: 0. No additional source-order, declared host-interface, actual-response retention or automatic-advance defect was found in this bounded source inspection. The host API calls have not been exercised by this controller. Meaningful owned real-tool pending/completed fixtures, independent pending-session recovery, complete raw request/response joins and actual journal observations remain required after a repaired source and independent assessment. A normal completed fixture alone does not prove crash persistence.

Q300's historical missing-API boundary remains. Native21 B14 launch identity is UNRECOVERED and its terminal result UNOBSERVED. No actor access, guessed identity, process lookup or this new producer repairs those missing facts. No candidate admission, grammar/control execution, source application, ownership release, Base/application/readiness/access, native/OS/C2/provider/product/Word/CI/SemVer or final gate follows. Every existing bootstrap/control/coverage debt remains pending.

END with1 defect,0 smells,0 nitpicks. Return the sole report writer lease to Root. No remediation or confirmation pass follows this audit.
