# F-X307 scoped local verification

Actual local gate: pass. Final sprint acceptance: pending.
Immutable claim Base: `f93cf5c4a8b0e52ce76745c83e52170bde3c735b`.
Source checkpoint Head is recorded in the subsequent structured handoff.
This is the Claude INT verification receipt, not an independent microscope.

`FEATURE.patch` (`dc45b2f2`, without the pin) then `PIN_UPDATE.patch`
(`ffb15d47`) reproduce every changed source and HLD file, recorded in
`/private/tmp/s961-f307-impl-1`. The INT then rewrapped one HLD04 line (docs
only) after microscope pass 3 nitpick N5.

## INT decisions recorded in the plan

- D-F307-1: a private bounded scratch writer over the fixed S backing records
  overflow so ZipWriter finish always completes and nothing prints.
- D-F307-2: the POWERPOINT_SHA256 container pin changes only in the labelled
  behavior commit, backed by `CONTAINER_DELTA.json`.
- D-F307-3: one additive doc-hidden public method,
  `OpcPackage::from_reader_with_limits_unretained`, lets discarded reads skip
  capture, with identical mandatory reads, limits and errors.

## Local evidence

All runs are under `/private/tmp/s961-f307-impl-1`.

- Old source REDs after semantic readiness (runs 002 to 004): offered bytes,
  Deflated media and Word and PowerPoint carriers. Functional and first-error
  controls pass on old source as designed.
- Prior-version REDs: canonical overflow finish error and a library stderr
  line (031, 032). Mutation REDs: discarded reads capturing again (050, 053,
  088, 089, 090), offset and data-end audit checks deleted (062, 063). The
  template mutant (091) is equivalent because every bundled template entry is
  0o600.
- Container delta: identical member names, order, inflated bytes, CRCs and
  sizes, with only media and thumbnail entries changing from Deflated to Stored.
- Final source: all fx307 controls pass (097), oxml-opc lib 106 default and 132
  all features, rpptx lib 227 with three corpus-only failures and fx215 passing
  against the canonical corpus, rdocx lib 1142 with the same four Base and
  environment failures, `cargo fmt --all --check`, strict Clippy on oxml-opc,
  rdocx and rpptx, binding and wasm32 checks all exit 0. No run prints a
  ZipWriter drop line.

## Independent review chain

All reviews are copied verbatim beside this receipt.

- `F-X307-implementation-pass-1.md`, 0 defects, 3 smells.
- `F-X307-implementation-pass-2.md`, 0 defects, 1 smell.
- `F-X307-implementation-pass-3.md`, 0 defects, 0 smells for the whole
  feature.

## Limits

The chart pixel test passes both SHA pins and stops at the pinned Poppler
check (Q-S961-INT-01). Integration, CLI, doctest and Python suites, the fx220
corpus tests, non-macOS targets, the full-ZIP receipts at the integrated
source, the hash harness (expected unchanged because it hashes inflated
members), the F-X286 overlay composition, and RSS and timing remain pending.
Opening now recompresses each eligible entry once, which the consolidated
timing campaign must measure. No Done or issue closure is claimed.
