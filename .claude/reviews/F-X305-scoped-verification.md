# F-X305 scoped local verification

Actual local gate: pass. Final sprint acceptance: pending.
Immutable claim Base: `7d950f5a2b433371231f62025612948728563ca2`.
Worker diff SHA256 `b3daab39a6cae3c51cb37efcd346856480cf158a5398f339f21580deac60455f`,
equal to `/private/tmp/s961-f305-impl-1/FEATURE.patch`.
Source checkpoint Head is recorded in the subsequent structured handoff.
This is the Claude INT verification receipt, not an independent microscope.

## Predecessor and mutation evidence

All runs are under `/private/tmp/s961-f305-impl-1`.

- Predecessor feature off: all controls GREEN (runs 05, 28, 48), matching the
  sequential expectations.
- Predecessor feature on: functional assertions pass, then the activation
  predicates are RED (runs 05, 29, 49). The group-page control was RED before
  the flat-page restriction (run 31).
- Targeted mutations, each restored and hash-verified: later panic resumed
  before the earlier error (45), every image admitted to pairing (46),
  group-only flat exclusion (47), a result held into the next window (94) and
  a join before the earlier job (95). Each is RED, and diffs for 94 and 95 are
  kept.

## Final source

- Controls feature off twice (96, 97) and on five times (98 to 102): ten of
  ten GREEN each, and all seven sets of 19 outputs byte-identical to the
  predecessor.
- Full oxml-pdf lib off and on (103, 104): 135 passed, 1 ignored, 1 failed on
  the pinned Poppler version, an environment item for the final gate.
- Strict Clippy off and on (105, 106), rustfmt on changed files (107) and
  `cargo fmt --all --check` (INT, `/private/tmp/s961-f305-int-1`), exit 0.
- Consumer checks off and on (108, 109), both CLIs with no default features
  plus parallel (110) and the wasm32 check with parallel unified (111), exit 0.
- rdocx and rpptx pdf and raster filters off and on (76 to 79), identical
  outcome sets, with the rdocx pdftotext pin as the same environment item.
  Later changes compile only in the oxml-pdf unit-test build.

## Independent review chain

All reviews are copied verbatim beside this receipt.

- `F-X305-implementation-pass-1.md`, 0 defects, 4 smells.
- `F-X305-implementation-pass-2.md`, 0 defects, 2 smells.
- `F-X305-implementation-pass-3.md`, 0 defects, 0 smells. It confirms every
  probe and the partner gate compile only in the oxml-pdf unit-test build.

## INT clarification

Page content pairs only pages whose top-level content has no group or
marked-content container, recorded in the plan, because content emission
recurses through both and the worker stack is 2 MiB.

## Retained failures and limits

Runs 02, 03, 09, 50 to 53 (stale predecessor binary), 68 (scheduling-dependent
assertion, since replaced) and 84, 85 (typo build failures) remain retained.
Path-export atomicity, installed wheels, both CLIs on and off, the integrated
hash and pixel gates on and off, and memory and timing qualification remain
pending. Harness is deferred to the final sprint gate, expected unchanged. No
Done or issue closure is claimed.
