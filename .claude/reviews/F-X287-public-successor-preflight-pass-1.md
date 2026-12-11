# F-X287 public successor transport, preflight pass 1

Root independently read both complete proposed controllers, their manifest,
input maps and report. The author is the separate F287 worker. Carrier
correctness is delegated to the separate affected microscope and is not
duplicated here. No carrier adoption, build, import or runtime occurred.

Defects: 1. Smells: 0. Notes: 0 in this transport scope.

## D1, a fallible postguard precedes the durable child receipt

`/private/tmp/rdocx-s961-f287-implementation-1/public-successor-preparation-1/build-ordinary-dev-artifact.py:26`

The completed subprocess at25 is followed by guards() before its exit and
timestamps are recorded at30. A missing or unreadable pinned source, tool,
receipt or executable makes Path.read_bytes raise inside that guard. The raw
streams survive, but the completed child's actual exit and completion receipt
do not. A hash mismatch returning false is recorded, while this other guard
failure loses the same required provenance.

`/private/tmp/rdocx-s961-f287-implementation-1/public-successor-preparation-1/run-public-successor.py:41`

The recorder has the same defect. Its row evaluates guards() before appending
or writing the completed child receipt. This applies to successful producers,
failed tests and the last postguard. Persist actual argv, exit, times and raw
stream identities first, then attach the postguard result or exception and
stop. Preserve the immutable proposal. No actual missing input or lost
runtime receipt is alleged because this packet is unexecuted.

## Other transport assessment

No additional finding. The full4440 tracked source/resource map includes the
embedded assets and33 TTF paths, distinct from Native v8's bounded240 map.
Exact proposed carrier adoption is required before execution. Formatter scope
is the CLI carrier only, with a retained before/after map and subsequent full
read-only format check. Source/resources, tools, configuration discovery,
original six ZIPs, authentic A and historical receipts are separately guarded.
The current environment has no inspected compiler, interpreter or Cargo-home
override. Actual tool-version equality and identified ordinary DEV packaging
remain required, rather than optimized or final qualification.

Wheel member uniqueness, complete RECORD coverage, source payload equality,
installed payload checks and isolated actual import precede public tests.
The runner requires fourteen unique passed Python cases, successful fresh CLI
main/harness production, exact three-case collection and membership, retained
and actual binary hashes, one separately labelled fallback invocation and
strict affected CLI lint. Compilation, setup, skipped cases and semantic
failure cannot count as success. Old emitted Native paths are not reused as
historical binary guards. Unperformed native, schema, complete installed,
typing, package, WASM, hash and final union obligations remain pending.

Manifest SHA256 is
`5188e7ed8a6ff1e4b57ee130f4d093fc113ed8f0c293afcca39799682ac4c9fa`.
All twelve members authenticate. Builder is
`87edba78e7c6a624e39e810ba3b72c139bf392856aa284cbcf9cda16ccb1bfa1`,
runner is
`2d3a3396ecd2e7b0ab5fc8b3e4fde0b4ab077bc62c82deb819e84b68d400bcd8`
and inputs are
`124e09df10381dda20121e53b87a3e7ad0f243b60b139d585daa25065cebcfb6`.
Pinned tools and original input bytes also authenticate. No runtime result,
completion or permission is supplied by this review. This review pass ends.
