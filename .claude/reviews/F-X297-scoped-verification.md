# F-X297 scoped local verification

Actual local gate: pass. Final sprint acceptance: pending.
Immutable claim Base: `44d5c373ff1b2d1a4db605055349be20a6aaa6fb`.
Composed worker HEAD: `7d950f5a2b433371231f62025612948728563ca2`, reached by
fast-forward after the reviewed work was preserved in stash
`f7071ebf80b91b165b4afde32b8c5d8636b2c109`.
The mechanism and Body-key source commits and the handoff follow this receipt.
This is the Claude INT verification receipt, not an independent microscope.

Composed diff, eighteen files, SHA256
`54928cf452b13ccc296f81402b18b77504815f2f66340b371b849f9d90fe6257`.
`MECHANISM_COMPOSED.patch` then `BODY_KEY_COMPOSED.patch` reproduce it exactly.

## Predecessor evidence

Three old positive controls and six genuine semantic-ready REDs (four receipt
slots, the owned decline five properties and the Body-key producers) at their
original sources. `/private/tmp/s961-f297-missing6-continuation-4/predecessor-1`.
Earlier permission, abi3, check and clone-unit failures remain retained and
are not counted as REDs.

## Current GREEN and remediation

- Reviewed GREEN10 controller attempt 1 (admission pass 3, 0 defects, 0
  smells) passed nine cases and failed case 9 at binding document.rs:20761.
  `/private/tmp/s961-f297-current-green-1`. That failure is retained. Old
  source probes proved it a fixture premise, identical at Base.
- Remediation `/private/tmp/s961-f297-remediation-1`: D1 owned-decline join
  legs, D2 stored Body-key controls and D3 patch split. Mutant runs 21 to 25 and
  32 went RED as intended. Body-key RED on mechanism-only production in run 52.
  Final Native 5, binding ten plus new controls and full binding 36 of 36.
  Stale binaries in runs 40 and 41 are excluded.

## Composition over integrated F-X294 and F-X296

`/private/tmp/s961-f297-compose-1`. Seventeen files merged cleanly, HLD03 kept
both sides, and F-X294's test caller received `flush_to_package(None)`. The
staging roster is 203. All runs below bind the current bytes.

- `cargo fmt --all --check`, runs 01 and 12, exit 0.
- `cargo check --locked --offline -p rdocx -p rdocx-py -p oxml-opc -p rpptx --all-targets`, runs 02 and 14, exit 0. Mechanism-only check run 03, exit 0.
- Native fresh producer run 04 (`b6c30c38`), 33 of 33 selected fx297, fx296,
  f295 and fx237 cases, run 06.
- Binding fresh producer run 07 (`f4a86e68`), 9 of 9 fx297 and fx237 cases,
  run 09, and the full binding suite 36 of 36, run 10.
- `cargo clippy -p rdocx -p rdocx-py --all-targets --all-features -- -D warnings`, run 11, exit 0.
- All nine `comparison::tests::fx294_*` cases on the run 04 binary, run 15.

## Independent review chain

All reviews are copied verbatim beside this receipt.

- `F-X297-implementation-pass-1.md`, incomplete with no verdict, retained.
- `F-X297-implementation-callers-io-pass-2.md`, items 1, 2 and 5, 0 defects, 0 smells.
- `F-X297-implementation-ownership-key-pass-2.md`, items 3 and 4, 3 defects.
- `F-X297-implementation-pass-3.md`, whole feature after remediation, 0 defects, 0 smells.
- `F-X297-implementation-pass-4.md`, composition, 0 defects, 1 smell.
- `F-X297-implementation-pass-5.md`, smell closed, whole feature 0 defects, 0 smells.
- `F-X297-current-green10-admission-pass-1.md` to `pass-3.md`, controller admission, final 0 defects, 0 smells.

## Labelled behavior change

The ordinary internal Body lookup-key conversion is a separate intentional
behavior change. It lands as its own labelled commit after the mechanism
commit, with its own RED. Native fingerprints, end selectors, standalone
TableCell identity and the literal mandatory F-X286 comparator are unchanged.

## Limits

The full Native rdocx lib suite has not run on the composed bytes. The table.rs
commit-before-access order stays unpinned and the row and cell join leg is
unreachable, both judged acceptable. F-X295 work budgets for the new sites,
installed public and typing checks, F-X286 combined repair, hash, schema,
native, WASM, package and every final union obligation remain pending.
Harness is deferred to the final sprint gate, expected unchanged. No Done,
provider completion or issue closure is claimed here.
