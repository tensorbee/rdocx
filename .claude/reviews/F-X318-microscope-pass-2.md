# F-X318, all default aspects, pass 2

**Reviewed**: the remediation of pass 1 in the uncommitted working-tree diff of
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x318-claude`
(branch `work/f-x318-claude`, claim Base 5dde2616). `git diff` hashes to
sha256 82e055b92ff40ee4ae0ddf0828f59af966c6608c432af5f85caccff2750e81c2,
equal to the custody `F-X318-impl.diff`. Built files: `field.rs` 8b1027df,
`document.rs` 52a34bd2 (unchanged since pass 1), `integration_test.rs` 7911e570.
Delta against the pass 1 diff (`F-X318-impl.pass1.diff`, 454de9a5): a comment
of 5 lines and two changed product lines in `crates/rdocx/src/field.rs`, 59
added test lines and 3 changed ones in `crates/rdocx/tests/integration_test.rs`,
and a reflow of one paragraph each in `docs/hld/04-opc-and-packaging.md` and
`docs/hld/10-bindings-spec.md`.
**Verdict**: 0 defects, 0 smells, 1 nitpick

## Reviewer runs

Own export (`git archive 5dde2616` plus the custody diff, the three source
files hashed equal to the worker's) at `/private/tmp/s961-f318-mic2-export`, own
target `/private/tmp/s961-f318-mic2-target`, toolchain 1.97.1, `--locked
--offline --jobs 2`, `RUST_MIN_STACK=8388608`, oracle bin first on PATH. Both
were removed with `rm -r` after the runs.

- Fixed: `cargo test -p rdocx --test integration_test rich_merge_header_and_footer -- --nocapture`
  passes with 74 legs, all equal to the writer's `logs/fixed-green-run2.log`.
- X7, the region branch passing `&[]` for `shared_stories` at
  `crates/rdocx/src/field.rs:5484`, mutated sha256 402aa4b5 (the writer's value):
  RED in exactly `A4 region rich` and `A4 region sections`, each reading
  `held [("ref", "MailMerge1"), ("anchor", "MailMerge1")] unchanged false`.
  Restored to 8b1027df and checked by hash.
- Base: `field.rs` and `document.rs` set back to 5dde2616 (39efd021,
  0bba2cd6). The test fails at its single `assert_eq!`. 70 legs print, all equal
  to the writer's `logs/base-red-run2.log`, and the 68 older legs equal my pass 1
  Base run. Both new legs are GREEN on Base, `held [("ref", "Mark"), ("anchor", "Mark")] unchanged true`,
  so they are controls that only a broken exclusion turns RED. Restored and
  checked by hash.
- `cargo clippy -p rdocx --all-targets --all-features -- -D warnings` exit 0 and
  `cargo fmt --all --check` exit 0 on the remediated source.
- `git diff --word-diff=plain HEAD -- docs/hld/` against the Base shows only the
  planned insertions: the HLD 04 sentences after "new document scope.", "header
  and footer parts," twice, and the HLD 10 sentences after "transaction.". No
  other word moved. No line in either reflowed paragraph exceeds 80 columns.

The writer's pass 2 evidence was read rather than rerun: M1 to M15 rerun under
`mutants/pass2`, M4 now RED in `A4 sections`, `A4 region rich` and
`A4 region sections`. Controls regression 66, integration 14 plus 1 ignored,
lib 16, the 19 F-X316 digests equal to the Base
(`diff logs/base-f316-digests.txt logs/pass2/fixed-f316-digests.txt` is empty),
and the hash harness `49 entries match`.

## Pass 1 findings

| Finding | State | Evidence |
|---|---|---|
| S1, region exclusion of template-held headers had no discriminator | Closed | New legs at `crates/rdocx/tests/integration_test.rs:34290-34345`, expected lines in `EXPECTED`. X7 RED in both, Base GREEN in both |
| N1, `or_insert` precedence untested | Closed as recorded | Comment at `crates/rdocx/src/field.rs:6722-6726` states the rule and why only malformed input observes it |
| N2, HLD line lengths | Closed | `docs/hld/04-opc-and-packaging.md:2179-2208` and `docs/hld/10-bindings-spec.md:1817-1827` reflowed, word diff above |
| N3, unneeded `allow(clippy::type_complexity)` | Closed | Removed from `allocate_copied_story` (`crates/rdocx/src/field.rs:7580`), strict clippy passes. The remaining `allow` at `:7526` is on `rich_shared_companions`, which needs it |
| N4, message wording | Closed | `crates/rdocx/src/field.rs:7588` reads `document fragment story part {part} is missing`, the wording `crates/rdocx/src/document.rs:33833` already uses |

The two plan deviations are acceptable. N3 drops an attribute the plan's code
text carried that has no effect except silencing a lint that does not fire.
N4 changes the text of a message the plan's Error order already declares
unreachable, and no test or binding pins it. `patch_story_bookmark_names`
keeps `rich mail merge story part {part} is missing` at
`crates/rdocx/src/field.rs:7564`, which is right because only the rich merge
remaps call it. Neither deviation changes an A-ID, a mutant or the Semver
declaration.

## Defects

None.

## Smells

None.

## Nitpicks

- `/Users/atulsharma/rdocx-temp-custody-20261112/s961-f318-impl-1/F-X318-progress.md:145`,
  the `## Deviations` section still lists only the pass 1 items. The N3 and N4
  deviations and the two A4 region legs beyond the plan's A4 are recorded only in
  the remediation notes at `:200-218`. Carry them into the Deviations list so
  the completion handoff and AS_BUILT pick them up.

## Not found

- **correctness**. The remediation changes no behaviour: the only product lines
  are the removed attribute and the message text. Field.rs logic is otherwise
  byte-identical to pass 1 (the pass 1 and pass 2 diffs differ only in the
  comment, the attribute and the message).
- **tests**. The new legs build the region template from the same held header
  and `held_sect` as A4, compare the output header part against the template's
  own header bytes, and run both rich methods through `merged`, so the template
  is also checked unchanged. They are not vacuous: Base GREEN, X7 and M4 RED.
- **contract**. HLD 04 and HLD 10 still carry exactly the plan's HLD impact
  edits. Nothing public changed. `document.rs` is unchanged since pass 1.
- **panics**, **ooxml**, **structure**. No new code path.
- **prose**. The new comment and the reflowed HLD paragraphs hold no em-dash and
  no prose semicolon, and the writer's `logs/pass2/prose-check.log` reports 0
  violations.

Exit condition met: zero defects and zero smells.
