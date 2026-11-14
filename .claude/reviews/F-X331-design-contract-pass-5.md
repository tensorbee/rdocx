# F-X331 design contract review, pass 5

**Reviewer**: independent Codex agent `contract_331_333`.
**Reviewed**: custody revision 4, sha256 `d684f086d9dd93a1a17b5febea419eac6fff08a056a5b8f470e4fcb0e4bed67b`.
**Verdict**: 0 defects, 0 smells, 1 retained documentation nitpick.

This F-X331-only pass finishes the missing mutation and harness observations
from pass 4. It reuses the authenticated unchanged-source successes recorded
there. It executes no F-X333 composed source, repair or broad successor suite.
`DESIGN/` means `~/rdocx-temp-custody-20261112/s961-f331-f333-design-1/`.
`RUN/` means `/private/tmp/s961-f331-333-codex-c4/` and `P5/` means its `pass5/`
directory. No source, plan, status, commit or baseline was changed in the
repository. Scratch mutations were restored.

## Source and configuration

The scratch export is still Base `36456f3d`, with only the frozen F-X331
prototype restored. All five product-file hashes match the pass 4 receipt.
The three F-X331 source hashes are:

| File | sha256 |
|---|---|
| `rdocx/src/field.rs` | `d661d72efef17e15e8187d22fd21b10b29151687bb9e89404c47e33e8e825873` |
| `rdocx/src/template.rs` | `f8c1710f6cbc6f2cee5ad20938a030a587d1329698d1a7ff167050073a344bf8` |
| `rdocx/src/document.rs` | `075a539d53b387acddd65671e180cddc6416d8b5f4ecf17d30e2cf4839eea0f5` |

`rdocx-oxml` is the unchanged Base, not the F-X333 prototype. The probe is the
original 126-leg `DESIGN/r4/probes/fx331_333_probe_r4.rs`. Its negative boundary
legs are part of F-X331's declared kill-set comparison. No extra composed-story
probe was run.

Every command group authenticated its resolved cwd, explicit workspace and
`rdocx` manifests, cargo metadata workspace root and exclusive target directory,
the 358-input source manifest with its named prototype or mutant substitutions,
the plan and the probe. Each preflight and result is retained under
`P5/receipts/`. The restored prototype was also compared with pass 4's frozen
source hashes before execution and again after the campaign.

Configuration: toolchain `1.97.1-aarch64-apple-darwin`, toolchain bin followed by
the pinned oracle bin on PATH, `--locked --offline --jobs 2`,
`RUST_MIN_STACK=8388608`, and test/dev optimization level 1. The target is
`RUN/target`, exclusive to this one scratch tree. Optimization supplies semantic
evidence only. No timing, RSS or native acceptance is claimed.

The full configuration receipt is `P5/config.json`, sha256
`d6f1db06c4a199b1865615ac89a645c7f1b7002f189f3ff1a334cd381f1a4bc9`.
The index of every preflight and result receipt is `P5/receipt-index.json`,
sha256 `067de1f0c77aef614e24ff80a8720a99880639906195b098ae52413add45fa82`.

## Fresh observations

Render command:

```text
cargo test --locked --offline --jobs 2 -p rdocx --test fx331_333_probe -- --nocapture --test-threads 1
```

The five missing render campaigns completed with actual child exit 0. For each,
all 126 emitted observations equal that mutant's pinned custody log, and the
exact changed-leg set equals the contract. This compares individual results,
not only the number of changes.

| Mutant | Changed legs | Intended discriminator |
|---|---:|---|
| M1, every copy keeps names | 88 | Duplicate names and references resolving to the wrong copy |
| M2, no single-definition check | 3 | O7 publishes two `Loop` definitions, with the two O4 numbering changes |
| M3, stored main part counted again | 43 | Names that should be kept are all renamed |
| M5, kept names still trigger a header copy | 17 | First-copy and one-item duplicate headers |
| M6, switch kinds removed | 2 | Both K1 switch-kind legs fail to follow their copies |

The normal reader unit test already passed in pass 4. This pass executed the
four mutation checks below with:

```text
cargo test --locked --offline --jobs 2 -p rdocx --lib -- reference_switches
```

Each binary actually ran the named test and exited 101 with one semantic
assertion failure. These were not compile errors or unrelated panics.

| Mutant | Actual wrong value |
|---|---|
| M4, revision 1 reference kinds only | No remap for the local HYPERLINK where `MailMerge1` is expected |
| M6, no TOC/INDEX/XE switch kinds | No remap for `TOC` where its bookmark should become `MailMerge1` |
| M7, follow a target document | Renames the external target's anchor instead of returning no local remap |
| M8, find a switch by substring | No correct remap when a quoted tooltip contains a backslash-l |

The original independent partial pass 4 already observed M4, M7 and M8 render
kill sets of 7, 4 and 2 on the F-X320 Base. Those unchanged-source observations
remain attributed historical evidence. They were not rerun or relabelled as
fresh opt-level-1 executions. The fresh unit runs above close their missing
reader observations.

The mutation summary, with every changed label, is `P5/mutation-summary.json`,
sha256 `4dd19630fd8885d09d8b7a4162d720102cbe6572e0b26002bc9feb0c98c77b87`.

## Actual artifacts

The executed binaries were copied immediately after each group, before another
mutation could overwrite the cargo output. They remain under `P5/artifacts/`.

| Retained binary | sha256 |
|---|---|
| `M1-render` | `6c6f96ecb5596699fb4314226c9a7dfa4d002cf63a0ff59d4002562c33251a5b` |
| `M2-render` | `6b1bf4788295e101788efd275b1b90f8ccddca6eb11f036e76ab4fb5ea5b802a` |
| `M3-render` | `1645bc89988b954d197bba4f64fb3e00dd005aa438922ecaaa0a2d78b738b96d` |
| `M5-render` | `21eda267a09f79b2eb577863174c5e58843edc6b171c1772bf86bac541e77382` |
| `M6-render` | `22a9bf4fe14f714e22c15173e112a521e471a8c081c9f3215985d8ba30cd2802` |
| `M4-unit` | `b602f6930afc2faf0af77599d6a72fabd4394944618d8c48e4645ae8ef3b754a` |
| `M6-unit` | `750df7f72ce5978208c20a2b2cb2703636b7c45df28a9c85183d7b180e5e0188` |
| `M7-unit` | `473e1d49aaaa6f28689f7b806c142ab23efa7f70c5517361cc25c27d5de81753` |
| `M8-unit` | `f3bbbb079cc2426d71a379c138f4af85f573dde3fbd28dae8ab63d845ce6613e` |

Every retained binary and result log was independently rehashed after the
campaign. The resulting final authentication receipt is
`P5/final-authentication.json`, sha256
`d788b23c5feeb4a652201e71888737d287d2fe3faae2cf681c4396829db8d1f5`.

## Hash harness

After restoring the frozen F-X331 source, the actual command
`python3 scripts/hash_harness.py --check` exited 0 and reported
`hash_harness: 49 entries match`. The scratch-only environment adapter preserved
the original script and used a cargo shim to inject `--locked --offline --jobs 2`
into its internal sample-generator invocation. It did not alter the comparison
or use update mode.

The executed generator is retained as `P5/artifacts/hash-harness-generator`,
sha256 `863a3335ed5b17008d40a0e69530eff38425a53e2f5697f61d4506f65e081386`.
The generated sample files and their hashes are recorded in the final receipt.
The 49-entry baseline has identical before/after sha256
`a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`, equal to
the frozen Base. No baseline was re-recorded.

## Applicable successful evidence reused

The pass 4 source and input identities remain unchanged. Its normal reader unit
passes, original 126-leg output comparison, 70-row F-X329 output comparison with
exactly 44 intentional expectation changes, and actual regression result of
2533 passed, 0 failed and 7 ignored remain applicable. All 2540 regression
outcomes equal the independently authenticated Base result. Those broad binaries
were not rerun solely for this closure record.

The bounded integration result remains 586 passed, one intentional F-X329
expectation failure, 8 ignored and 6 filtered. Its 595 per-case observations
match Base except that expected assertion change. Implementation must rewrite
only the 44 changed F-X329 rows and add the promised asserting regression in
the existing integration entrypoint. This prototype review is not implementation
completion.

## Defects

None found in this F-X331-only pass.

## Smells

None found.

## Nitpicks

- `DESIGN/F-X331-design.md:308`, retain Q-F331-4 explicitly as answered by the
  INT's F-X348 intake. Its inventory at line 112 and outside-scope note at line
  299 still need the same destination. This is the existing documentation
  nitpick, not a new product finding or an unanswered product choice.

## Pending final riders and boundaries

The four external oracle cases listed in pass 4 remain pending after their
actual conversion children stalled. This pass did not retry them. They exercise
unchanged authored table styles, section layout, theme/fonts and ODT fixtures.
Their constructors, source inputs and oracle commands do not reach template
repeat import or the reference-slot remapping. Their exact identities and
failure observation are retained in pass 4 and `RUN/base-oracle-stall.json`.
This is concrete applicability for carrying their outcomes separately, not
pass credit or removal of an acceptance promise.

The archive's missing built CLI and git checkout retain the same two documented
export-test limitations. Their preconditions are unchanged, so this pass did
not rerun them merely to rediscover the failure. No successful whole integration
binary is claimed.

Final integrated `/verify --full`, applicable Python and union risk riders,
the required native session and sprint acceptance remain due. F-X331 A11's
Word 16.115 bookmark-position observation is still informative and unperformed
by this reviewer. The F-X333 D2/D3 findings and F-X353 provider work receive no
closure credit from this pass. Any provider change affecting these source or
input identities requires normal applicability review and affected checks at
the later claim Base.

All missing F-X331 local mutation and harness observations from pass 4 are now
closed. The named final riders and the known documentation nitpick remain
explicit. The review returns to the INT without changing the reviewed product.
