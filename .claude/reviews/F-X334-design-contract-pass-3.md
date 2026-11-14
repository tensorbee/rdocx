# F-X334, design contract, pass 3 continuation

**Status**: complete.
**Reviewer**: independent Codex agent `/root/contract_334`, invoked by the Codex INT under `/run-sprint`.
**Verdict**: 0 defects, 0 smells, 3 existing nitpicks. No new findings.

This completes the interrupted pass 3 against custody draft revision 3,
`~/rdocx-temp-custody-20261112/s961-f334-design-1/F-X334-design.md`, SHA-256
`86c96a1852444d9f9374537b855380bda4c64ee1f606e211ae5752196ea90b21`.
The original partial review remains unchanged in that folder, SHA-256
`6ead9d85d69e8c6e3499d14805b35373ed34b5b77c49335f982bf0818960d7b1`.
Its independently observed probe, strip, re-update, eight mutant, re-pin and
hash results remain attributed to that reviewer. They are not presented as
new executions by this agent. No canonical plan existed when this continuation
started. The review changes no product source, plan or sprint status.

## Source and configuration

Fresh `git archive 2523a3af` exports are retained at
`/private/tmp/s961-f334-codex-c3/base` and `proto`, with separate targets.
The prototype applies custody `proto/f334r3-proto.diff` without conflict.
Source hashes match the partial review exactly:

| File | Base | Prototype |
|---|---|---|
| `crates/rdocx/src/field.rs` | `1a57d36f` | `31e77a05` |
| `crates/rdocx/src/bibliography.rs` | `50fcb0f4` | `b6ff6755` |
| `crates/rdocx/src/document.rs` | `070bdd12` | `dd964f21` |
| `crates/rdocx/tests/regression_test.rs` | `4c36361e` | `4c36361e` |

There is no diff from `2523a3af` to canonical `36456f3d` under `crates/`,
`Cargo.toml`, `Cargo.lock`, `rust-toolchain.toml` or `.cargo/`.
The retained 358-input source manifests are `base-source-closure.sha256` and
`proto-source-closure.sha256` in the scratch root. Their SHA-256 identities are
`793c0c6da6a92805065ddcf26f5b4ad5a5974cd0f31404209a87ba6b6bdecad4` and
`870f7d0def6292e80922600d9dc1d9fca2d53253fe01fc0ae934854829d51eda`.
Every manifest input was rehashed after the mutants. Both complete closures
were restored exactly.

All Cargo commands use toolchain `1.97.1-aarch64-apple-darwin`,
`--locked --offline --jobs 2` and `RUST_MIN_STACK=8388608`.
The semantic continuation sets `CARGO_PROFILE_TEST_OPT_LEVEL=1` and
`CARGO_PROFILE_DEV_OPT_LEVEL=1` identically on both trees, with
`/Users/atulsharma/.local/share/rdocx-oracles/bin` on `PATH` after the toolchain.
The INT expressly authorized this configuration for the remaining semantic
and deterministic work-count evidence. It provides no timing, RSS, installed
binding or native application acceptance claim. `semantic-config.json` retains
the exact configuration.

## Newly executed evidence

### Lib cases and re-pins

Both default-profile whole-lib attempts completed the same 1230 cases before
their last case was deliberately stopped. Each retained 1215 passing cases,
13 ignored cases and the same two Poppler version failures. The initial runner
had omitted the pinned oracle directory and found Homebrew Poppler. These are
partial attempts, not completed whole-suite successes. Their logs, sorted
outcomes and identified artifact hashes remain in `*-lib.log`,
`*-default-lib-partial.outcomes` and `*-default-partial.json`.

Both named environmental failures were then executed through the identified
existing binaries with pinned Poppler 26.01.0. Each tree passed both cases,
with actual child exit 0. Evidence is `*-lib-pinned-poppler.log` and `.status`.

The only remaining lib case,
`document::tests::body_lookup_work_is_linear_at_250_and_1000`, asserts traversal
counts, excesses and reopened equality rather than elapsed time. It passed on
both semantic-profile artifacts with actual child exit 0. The exact artifacts
are recorded in `*-semantic-lib-artifact.json`, with SHA-256:

- Base: `ea2e25f3817c4b1f704fa6e8259d76a5aa26e4f51129fdff2b10379d52aa694f`.
- Prototype: `6a9d658e24a1bbd1520b9cf4b32923480ad2f521497f91d1edf696130dea68b3`.

Together these attributed observations cover all 1231 lib cases, with 1218
passing and 13 ignored on each tree. This is a composition of the explicitly
identified executions, not a claim that one default-profile whole-lib command
completed. All twelve `issue289_` cases and both named F-X320 tests passed on
both default-profile trees. The prototype's four declared re-pins therefore
have actual fixed-source evidence on the canonical composition.

### Whole regression and Word-captured comparisons

Both complete semantic-profile commands passed:

```text
cargo test --locked --offline --jobs 2 -p rdocx --test regression_test
2533 passed, 0 failed, 7 ignored, 0 filtered out
```

Actual child exits are 0, recorded at 13:48:20 UTC for Base and 13:48:21 UTC for
prototype on 2026-11-14. All 2540 sorted per-test outcomes are equal. The 79
Word-captured comparisons retain 78 passing and one ignored case on each tree,
with no re-pinned comparison. This is existing captured-input regression
evidence, not a new Word session.

The raw logs are `*-semantic-regression_test.log`. Sorted outcomes and the
79-case mapping are `*-semantic-regression.outcomes` and
`*-semantic-regression-result.json`. Identified binary SHA-256 values are:

- Base: `76ec7ebdc37a3a7953243f00839b9b91a12c198d7fb5219b83a91548e0e1daba`.
- Prototype: `4dd7344fca9d674c2167179a2806b55d24e2480c063ae1d3f24bccc0d3dabf3e`.

The INT and the F-X331/F-X333 reviewer received these exact records for bounded
unchanged-input reuse. No additional Base regression was requested.

### Remaining mutants

Each remaining mutant was applied to freshly restored composed sources,
successfully built, then executed through the custody 50-leg probe. Every
build and probe exited 0. Every differing-leg report is byte-identical to its
custody `logs/r3-mutants/*.legdiff`, including the actual refusal and namespace
observations, not merely the total count.

| Mutant | Differing legs out of 50 |
|---|---|
| M2 | 4 |
| M4 | 8 |
| M6 | 2 |
| M7 | 7 |
| M8 | 10 |
| M9 | 2 |
| M10 | 4 |
| M11 | 2 |
| M12 | 6 |
| M14 | 3 |
| M16 | 14 |

`continuation-status.txt` retains source hashes and actual child outcomes.
`mutants-result.json`, the individual build/probe logs and `.legdiff` files
retain the comparison. The eight mutants actually reproduced by the original
partial reviewer remain historical evidence at the same source identity.

### Formatting and lint

`cargo fmt --all --check` passed on the composed prototype. After the final
mutant build, the authenticated export-only probe was removed from that scratch
export before checking the repository's actual targets. Its custody source
remains untouched. `export-probe-removal.json` records the identity and action.
After full source restoration, this command passed with actual child exit 0:

```text
cargo clippy --locked --offline --jobs 2 -p rdocx --all-targets --all-features -- -D warnings
```

Evidence is `proto-fmt.log`, `proto-clippy.log` and `continuation-status.txt`.

## Historical evidence and final debt

The original partial review independently observed equal whole integration
outcomes at these source identities: 591 passing, eight ignored and the same
two export-environment failures on both trees. Its scratch binaries and raw
logs were deleted by that reviewer, as its lines 91 to 93 disclose. This
continuation retains that attributed observation without inventing artifact
custody or a fresh execution.

The F-X331/F-X333 reviewer's later matching Base integration attempt completed
the non-oracle cases but stalled in four LibreOffice cases. It is explicitly
partial and supplies no new aggregate pass or native acceptance credit.
No such external case was repeated here. Python and CLI qualification remain
at the final integrated gate, as Q-F334-7 states. The full integrated gate,
applicable oracle riders and final sprint acceptance remain due.

## Defects

None. Zero new or unresolved defects in this contract pass.

## Smells

None. Zero new or unresolved smells in this contract pass.

## Nitpicks

The original three nitpicks remain for INT adoption. They require plan wording
and pin corrections, not a product repair:

- **N1**, `~/rdocx-temp-custody-20261112/s961-f334-design-1/F-X334-design.md:21`,
  `:237` and `:361`. Re-pin to integrated canonical F-X320, acknowledge
  `document.rs` `dd964f21`, and remove the stale claim-readiness wording.
  The actual canonical lib coverage above is 1231 cases, with the composition
  of execution configurations stated explicitly.
- **N2**, `~/rdocx-temp-custody-20261112/s961-f334-design-1/F-X334-design.md:244`.
  Name `fx320_writer_root_declarations_follow_the_writer_order` beside the
  production callers in Dependency readiness. The prototype already passes
  its binding list, and the actual test passed.
- **N3**, `~/rdocx-temp-custody-20261112/s961-f334-design-1/F-X334-design.md:392`
  and `:276`. Attribute FW-T3's accepted redundant end run to this story's
  simple-heading conversion under a foreign `w` root, rather than calling it
  a producer-authored end run.

The contract has no remaining defect or smell preventing approval after these
wording corrections are adopted. This reviewer does not approve or edit the
plan and returns control to the INT.
