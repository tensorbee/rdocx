# F-X299 scoped local verification

Actual local gate: pass. Final sprint acceptance: pending.
Immutable claim Base: `a06cef28c8a9fd87258e72529a61125631e91f2d`.
Composed worker HEAD: `7d950f5a2b433371231f62025612948728563ca2`, reached by
fast-forward after the reviewed work was preserved in stash
`ef768581cde25d37e5a65be760f02fdb5b74214c`.
Source checkpoint Head is recorded in the subsequent structured handoff.
This is the Claude INT verification receipt, not an independent microscope.

Composed diff over the claim-time branch head: twelve files, SHA256
`68080eaed517e8a1e911c6c49190cbfd9f31ab2ac040b3c4053df31c23d6810a`.
Claude rechecked that runs 03 to 10 below bind all twelve current file hashes.

## Old algorithm baseline

Reviewed controller `1f4f700e` (source and transport review pass 3, 0
defects, 0 smells) ran under pinned python3.14.7 on map `0ded8b4f` with a newly
created owned target. Six genuine semantic-ready work REDs: package key
backing, media bucket backing, field vector backing, master child storage,
import maximum visits 9, OPC checker work [3, 2]. Both positive controls
passed. `/private/tmp/s961-f299-claude-baseline-1/baseline-1`. The first
attempt refused at admission because the macOS python shim injected SDKROOT,
with no effect. It is retained.

## Implementation and remediation evidence

- New A1 to A6 controls recorded REDs on the old algorithm in
  `/private/tmp/s961-f299-impl-1` runs 02 to 04, then GREEN with the eight
  baseline cases and both F-X295 clone predicates in runs 20 and 21.
- Review S1 remediation added the A3 no-hit invalid source discriminator and
  the signing first-error control. Mutants M1 to M4 went RED in an isolated
  worktree with its own target. `/private/tmp/s961-f299-s1-fix-1`.

## Composition over integrated F-X296

`/private/tmp/s961-f299-compose-1`. Ten files merged cleanly, two conflicts
kept both features, and one F-X296 PPT test adapted to the Arc fields after
a retained failed check (run 02).

- `cargo fmt --all --check`, run 03, exit 0.
- `cargo check --locked --offline -p oxml-opc -p rpptx -p rdocx --all-targets`, run 04, exit 0.
- oxml-opc with `digital-signatures`, run 05, 16 of 16: F-X299 controls, the
  signing control, the F-X295 package clone predicate and all eleven F-X296
  OPC controls.
- rpptx, run 06, 14 of 14: all F-X299 cases, A1 to A6, the F-X295
  presentation clone predicate and the F-X296 PPT control.
- rdocx F-X296 Native controls, runs 07 and 08, 18 plus 3, which also cover
  Word over the shared OPC uniqueness leaf.
- `cargo clippy -p oxml-opc -p rpptx -p rdocx --all-targets --all-features -- -D warnings`, run 09, exit 0.

## Independent review chain

All reviews are copied verbatim beside this receipt.

- `F-X299-old-baseline-source-transport-pass-1.md` to `pass-3.md`, final 0
  defects, 0 smells.
- `F-X299-implementation-pass-1.md`, 0 defects, 1 smell.
- `F-X299-implementation-pass-2.md`, S1 closed, 0 defects, 0 smells.
- `F-X299-implementation-pass-3.md`, composition against both plans, 0
  defects, 0 smells, SHA256
  `992227d5d6168f1eefe8484827c2d620b18bcd7f306ad6fb84eb53c82579b0dc`.

## Retained failures and limits

The baseline admission refusal, the A5 fixture premise failure, the first
clippy needless_borrow failure, the composed E0308 check and the three rpptx
corpus tests that need the canonical corpus remain retained. The F-X295 plan
row at line 332 is now stale against the adapted predicate and is recorded for
final completion.

Python and binding consumers, the full rpptx lib with corpus, rpptx
integration tests, no-default-features, WASM, numerical and catalogue growth,
hash, schema, native, typing, package and every F-X286 and final union
obligation remain pending. Harness is deferred to the final sprint gate,
expected unchanged. No Done, provider completion or issue closure is claimed.
