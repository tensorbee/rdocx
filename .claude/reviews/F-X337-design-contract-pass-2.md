# F-X337, design contract, pass 2

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

**Reviewer**: Codex, independent agent `/root/contract_337`, on 2026-11-14. The reviewer did not write the revised plan or the INT's composition. This is contract closure, not implementation approval or provider completion.

**Reviewed**: `.claude/plans/F-X337-design.md`, draft revision 3, SHA-256 `7c5dfd45a2f6cff9e685c2eff3aecbb518ada7b84facc41e2fc771df556f9633`, and the current F-X335 clarification composition. The prior independent pass 1 remains unchanged. No custody story `HANDOVER.md` exists.

`R/` below is `/private/tmp/s961-f337-codex-c1/`. The parent INT's separate composition export is `/private/tmp/s961-f337-codex-r3/`. That in-flight tree and target were read only by this reviewer.

## Prior findings

| Finding | Disposition |
|---|---|
| S1, positional-tab exclusion and whitespace-blind evidence | Closed in the contract. A10, Q-F337-4, evidence limitations and HLD qualification now name both hyphens and positional tabs. Existing F-X349 owns the actual projection repair. No claim says a non-whitespace comparison proves preservation of a tab |
| S2, stale complex-field omitted-axis sentence | Closed. The sentence now states that a code-styled complex field result becomes a code span under rule 7 and A9, with F-X349's projection omissions kept separate |
| N1, stale readiness and unanswered routing text | Closed. The draft names current F-X335 product `9bb2300a`, its clarification and pending integrated readiness. Q-F337-4 records the answered F-X349 disposition |
| N2, mutant numbering | Closed. All thirteen actual mutant artifacts are listed, M4 is the predecessor and M9 has no artifact. Number labels are explicitly distinguished from execution counts |
| N3, joined-code form whitespace | Closed. The stray trailing spaces are removed |

The F-X349 repair itself is not closed by these documentation changes. Its three projected characters remain a separate final acceptance obligation.

## Composition identity and evidence

The product composition is `crates/rdocx-html/src/markdown.rs` SHA-256 `b6398b97e135f5b1b079a7a987696bfe0ec0386f7d3ca98c245e229f37ed7429`. Its difference from the old F-X337 prototype `0f703925` is exactly the provider's dual Unicode flank readings, delimiter-character method cleanup and corrected comments. The F-X337 code-piece and field-code changes remain present. `lib.rs` is `ca7f8bc9`, and the INT's regression file is `e5815cf0`.

**INT-executed observation, independently inspected**: the focused composition command completed with actual child exit 0 and all seven tests passed, including the current F-X335 emphasis matrix, F-X337 code-run body test and five existing controls. The raw result is `/private/tmp/s961-f337-codex-r3/logs/composed-body.log`, with child exit in `composed-body.exit` and source hashes in `composed-sources.sha256`. The log identifies the optimized test profile and successful binary execution. This reviewer consumed that actual result and authenticated its source files, but did not launch or impersonate the INT's execution.

**Reviewer-executed discriminator**: a bounded document-level matrix challenges the new flanking readings beside code. The matrix uses thirteen differing Unicode characters, all eight combinations of bold, italic and strikethrough on either side, five boundaries and ten core patterns, for 41600 cases. It covers:

- Code next to ordinary Unicode text, Unicode inside code, and code/code joins in both directions.
- Adjacent runs, a simple field, a complex field result, a hyperlink and a space between runs.
- Three-core cases with a code run between two Unicode cores, including mixed emphasis.
- U+000B, U+0085, U+2028, U+2029 and circled or squared Latin letters from each affected range.

The generator uses the existing `HtmlInput` writer harness. U+000B is exercised in that direct model fixture, not through package admission. It does not claim that XML 1.0 or `Document::from_bytes` accepts that control character.

| Actual check | Result |
|---|---|
| Fresh-target generator compile and test | Child exit 0, all 41600 cases emitted |
| pulldown-cmark 0.13.6 | 41600 checked, 0 failing |
| cmark-gfm 0.29.0.gfm.13 through the pinned binding | 41600 checked, 0 failing |

The successful generator used explicit manifest `/private/tmp/s961-f337-codex-c1/tree/Cargo.toml`, working directory `/private/tmp/s961-f337-codex-c1/tree`, and fresh exclusive target `/private/tmp/s961-f337-codex-pass2-target`. Toolchain 1.97.1, pinned oracle bin next in PATH, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, and environment `CARGO_PROFILE_TEST_OPT_LEVEL=1` were used. This is semantic evidence with no performance claim.

The pulldown judge was built independently in `/private/tmp/s961-f337-code-judge-pass2/` with its own exclusive target, pinned 0.13.6 and the workspace's `default-features=false, features=["html"]` configuration. Its source is the prior authenticated judge. An initial setup using default features could not resolve offline `getopts` and is retained as failed setup in `R/logs/pass2/judge-build.log`. The corrected, matching-feature build passed in `judge-build-2.log`. The cmark judge and binding retain the prior pass's exact source and library pins.

Successful probe evidence is in `R/logs/pass2/unicode-dump.log`, `unicode-dump.exit`, `unicode-pulldown.log` and `unicode-cmark.log`. The dump is `R/dumps/unicode-pass2.tsv`, the scratch harness is `R/probes/space.unicode-pass2.rs.txt`, and `R/logs/pass2/RESULTS-IDENTITY.json` records their hashes alongside source and judge identities. The old broad suites, sample/hash checks and thirteen mutant observations were not rerun because this review changes no product rule and the affected composition received the focused checks above.

## Invalid initial attempt and target-sharing deviation

Before the successful run, the reviewer incorrectly launched the following command from the canonical worktree, without an explicit manifest:

```text
cwd: /Users/atulsharma/Documents/projects/tensorbee/rdocx
selected workspace manifest: /Users/atulsharma/Documents/projects/tensorbee/rdocx/Cargo.toml
CARGO_TARGET_DIR=/private/tmp/s961-f337-codex-c1/target
cargo test --locked --offline --jobs 2 -p rdocx-html --lib -- --exact f337_space::f337_space_dump --nocapture
```

This violated the standing rule against sharing a target between trees. Cargo actually ran, reported a finished test profile in 0.06 seconds with no compilation, then invoked the old `rdocx_html-acf6d7d145333578` binary. Its SHA-256 is `8982f22268854bf661b6623786ec60eb62b0c4a9893a40c7b62f1d82ba1ec94d`. The actual child exited 101 immediately on `unknown space u`. It is invalid evidence, not a product failure or a Unicode result.

The canonical source hashes remain `e0a6c16c` for `lib.rs` and `cba56df8` for `markdown.rs`. No canonical source was written. The intended scratch product already had hash `b6398b97`. The invalid raw log and exit are retained at `R/logs/pass2/invalid-cwd-attempt.log` and `.exit`, with exact argv, manifests and full source/artifact hashes in `invalid-cwd-provenance.json`.

The old target was quarantined for this pass. No pass 2 generator, judge or semantic result uses it. Before retry, the reviewer authenticated the explicit scratch manifest and working directory using `pwd` and `cargo locate-project`, then selected the fresh target named above. The valid source and artifact chain is recorded separately from the failed attempt.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Contract closure and remaining gates

The code join, empty-run, padding, page-break and complex-field-code operations have concrete implementation paths and discriminating tests. The revised scope distinguishes the shared field projection's known omissions from F-X337's code serialization. The HLD wording and Semver statement agree with those contracts. No new public signature, type, module, trait or generic is introduced.

The current provider clarification composes and passes the focused observed checks. This supports contract approval after the INT records the observed composition identity in the plan. Actual F-X335 integration and completion still gate F-X337 claim and implementation. F-X349 remains responsible for the positional tab and two hyphens, with a whitespace-sensitive discriminator. Final integrated sweeps, the pinned executable leg where required, the hash harness and the full sprint gate remain pending.

This completes independent contract pass 2. No confirmation review is requested after this zero-finding result. Control returns to the integrator.
