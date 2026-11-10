# F-X287 public successor transport, affected preflight pass 2

Root independently read both complete controller deltas from immutable P1 to
`/private/tmp/rdocx-s961-f287-implementation-1/public-successor-preparation-2`.
This is the separate affected transport review. Carrier pass1's six unused
mutable bindings still need their own remediation. No source adoption, build,
import or runtime result is asserted.

Defects: 0. Smells: 0. Notes: 0 in the affected transport.

Transport D1 is corrected at builder run() and recorder run(). Each completed
subprocess first persists actual argv, exit and start/end timestamps with
postguard_pending true. Raw stream paths and hashes are attached and persisted
before the postguard. A raw-stream read exception is retained before rethrow.
Guard observations, including the formatter-specific reads, are inside the
protected observation. Boolean results or the actual exception type, message
and traceback are persisted before stopping. Failed child, mismatch and
exception paths retain their distinct outcomes. No retry or stale artifact
fallback is added.

All other producer, wheel/install/import, configuration, source/resource,
receipt, artifact and membership mechanisms remain byte-identical to pass1.
Both proposed carrier bodies and the input JSON are exact P1 bytes. Thus the
completed pass1 transport assessment applies outside this recording change.
Cell's actual separate carrier finding remains open and is not waived here.

The P2 manifest is
`d69d1ae216376a9b2762340f2f2ffbda16356095b4c54bf9117e3d86d9272465`.
All sixteen members authenticate. Builder hashes to
`2a44800ef01f36e0c74b3394d1395ea1df6711c999b896648a23032c23a13c8c`,
and runner to
`b5eed9f0f124d14376558c796e5f4b93cbc8f9bf791b018100125831071bad6b`.
Root also independently authenticated all4440 actual tracked worker files and
their tracked membership. Exactly the two proposed public carriers differ in
the proposed full map, and all240 declared inputs agree with that map. Pinned
tools, original inputs and retained Native receipts authenticate. None of
this is a new execution or retroactive resource guard for old Native results.

No recorder fault injection or product command ran. Actual source adoption,
owned formatting, successful ordinary producer, installed admission,14Python,
3CLI, separately labelled fallback and strict affected lint remain due. All
final sprint qualifications remain pending. This review pass ends.
