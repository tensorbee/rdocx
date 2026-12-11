# F-X296 scoped local verification

Actual local gate: pass. Final sprint acceptance: pending.
Immutable claim Base: `1f0a14f562b93432616abee2fd0f0c5c83199f40`.
Actual prior worker HEAD: `4d039454fcb401d638218f774637ef375417be91`.
Source checkpoint Head is recorded in the subsequent structured handoff.
This is the INT verification receipt written by Claude after the explicit
Codex to Claude handover. It is not an independent microscope.

Full tracked source map, 4647 files:
`e8362d0ca499f210b8cbac04f8b3e3ee3ff05aa0c4ccc71164d62831ebcad7af`.
Native `crates/rdocx/src/document.rs` SHA256:
`20e1136f16d72326102ea06db871bb70ff87af32d511a54741b715f581f360d0`.
Claude re-read all 4647 tracked bytes against that map with zero mismatches
before writing this receipt. Only this receipt, the copied reviews and the
plan checklist change after the observations below.

## Consumed actual observations

- `cargo fmt --all --check`, PID 68232, actual exit 0, and
  `cargo clippy --locked --offline -p oxml-opc -p rdocx -p rpptx --all-targets --all-features -- -D warnings`,
  PID 68324, actual exit 0. Both bound the map above with source, tool,
  config and owned-target guards true.
  `/private/tmp/s961-f296-scoped-prefix-3/COMPLETE.json`.
- Current composition, outer exit 0, 39 managed children, 33 unique selected
  cases PASS with zero ignored and all 15 final guards true. Native 21, OPC 11
  and PPT 1, one fresh default libtest producer and one listing per crate.
  This is the current F-X296 30 plus three F-X295 registry, sensitivity and
  scalar composition controls.
  `/private/tmp/s961-f296-composition-runtime-preparation-1/composition-1/COMPLETE.json`.
  Claude independently tallied the 33 per-case libtest summaries: each
  reports exactly one passed and zero failed.
- Genuine old-source semantic-before-work L RED at its original cohort. Cold
  owner and item visits 124/65, 244/125 and 484/245 at 60, 120 and 240, after
  all six physical, value, save and reopen semantics.
  `/private/tmp/s961-f296-old-l-preparation-3/native-old-l-3`. The current
  W3 case observes 6/6 cold and 4/4 same-state at the same sizes.
- Genuine old K/R work RED at its original cohort: 64 package queries visited
  4096 stored keys and one long-collision call compared 8384 items.
  `/private/tmp/rdocx-s961-f296-implementation-1/old-work-1`.
- Six external Rust borrow controls, two allowed uses and four actual
  E0502/E0505 refusals, at their original source cohort.

## Independent review chain

All reviews are copied verbatim beside this receipt.

- `F-X296-implementation-pass-1.md`, full implementation, 0 defects, 0 smells,
  SHA256 `ec6eaeae87b7453dd0bdd64f807302f2acab8ca08887b702b212767c87edc1de`.
- `F-X296-revision-fixture-and-remaining20-transport-pass-1.md`, affected
  deferred and live Field repair, 0 defects, 0 smells.
- `F-X296-canonical-composition-affected-pass-1.md`, composition through
  current F-X294, 0 defects, 0 smells, SHA256
  `fa942b567b8e00e95460a71cfb0cdf9ea8e79a377d103771757976f8ec7d2b87`.
- `F-X296-strict-lint-repair-affected-pass-1.md`, lazy let-chain and two test
  Err captures, 0 defects, 0 smells, SHA256
  `0154d6d76282b945b0456a2c9b83c7028a41aeabc7690d3bc8a6c343426d09d5`.
- `F-X296-type-alias-affected-pass-1.md` and its separate smells addendum,
  exact cfg(test) aliases, 0 defects, 0 smells, SHA256
  `940cb8132c250e99ac605940543d67bc1b749efbf4060d6cb5268f3e71df36e2` and
  `c565de82365d9b2dbbe287d7f4bbe3b3ad390a4172d47e74de0047abb36eaac7`.
- `F-X296-current33-runtime-preflight-pass-1.md`, runtime admission, 0
  defects, 0 smells, SHA256
  `922bed594752ec8c5d272d20bdab89090f1389fc86399b00f855cc438119ba6e`.

## Retained failures

Both original Field fixture failures, the first shared-target producer failure,
the misplaced old W3 listing, the E0515 current CHECK, the first PPT format and
arity failures, and both strict 101 invocations remain retained at their
original receipts. None is relabelled a pass.

## Metadata and limits

Affected prose and diff checks run only on this new metadata. No unrelated
product check, old control or suite is replayed for the agent change.

Installed additions and setters, original Issue437 and Issue445 consumers and
consolidated ordinary timing, RSS, full workspace, Native, Office and SDK,
F-X286 equivalence, typing and stubs, WASM, documentation, packaging, hash,
pixel and every risk rider remain pending for the final integrated union.
Harness is deferred to the final sprint gate, expected unchanged. No Done,
provider completion or issue closure is claimed.
