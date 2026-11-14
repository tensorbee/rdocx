# F-X337, design contract, pass 1

**Verdict**: 0 defects, 2 smells, 3 nitpicks.

**Reviewer**: Codex, independent agent `/root/contract_337`, completing the interrupted pass on 2026-11-14. The earlier partial reviewer is not represented as this reviewer. Its report remains unchanged in custody at `~/rdocx-temp-custody-20261112/s961-f337-design-1/F-X337-design-contract-pass-1.md`.

**Reviewed contract**: custody `F-X337-design.md`, revision 2, draft, SHA-256 `d6c2c3f9c5675816bb57182c0a5cc6345cdc6228022de2ff3ec4a15994283928`. No story `HANDOVER.md` exists in that custody folder. The sprint handover and the partial review supply the resume record.

`D/` below is `~/rdocx-temp-custody-20261112/s961-f337-design-1/`. `R/` is `/private/tmp/s961-f337-codex-c1/`. Findings against the draft use its custody path, since there is no canonical F-X337 plan yet.

## Independent continuation and provenance

A fresh `git archive 36456f3d` export under `R/tree/` received the custody F-X335 product, expectation and test diffs, then the F-X337 body-test diff. `git diff 5acc504e 36456f3d` shows no change in `crates/rdocx-html`, `crates/rdocx/tests/regression_test.rs` or `crates/rdocx/src/html.rs`, so this preserves the interrupted pass's source pin. This is a scratch reproduction, not implementation or a worker claim.

The export has one exclusive target, `R/target/`. Every direct Cargo command used toolchain 1.97.1, `--locked --offline --jobs 2` and `RUST_MIN_STACK=8388608`. The hash script's Cargo child used a scratch executable wrapper adding the same flags. The prototype was restored and hash-checked after mutation. No baseline was recorded.

Authenticated inputs are recorded in `R/INPUTS.json`:

| Input | SHA-256 prefix |
|---|---|
| F-X335 predecessor `markdown.rs` | `07ccb427` |
| F-X337 prototype `markdown.rs` | `0f703925` |
| F-X335 `lib.rs` | `ca7f8bc9` |
| F-X337 body-test block | `e763f9af` |
| Harness | `e5dc0508` |
| pulldown-cmark judge | `78eeb543` |
| cmark-gfm judge | `ee7e3030` |

The cmark-gfm leg used the existing isolated venv at `/private/tmp/s961-f335-impl2-venv/`, read-only, with library version `0.29.0.gfm.13`. Custody wheel hashes match the design: cmarkgfm `974eb8a6`, cffi `661c298b`, pycparser `a076f3f4`. This is the binding leg accepted by Q-F335-2, not the separately pinned executable.

## Completed observations

`R/logs/controller.log` records each actual child exit. Test exits of 101 below are assertion failures after successful compilation, not build failures.

| Check | Actual independent result | Evidence |
|---|---|---|
| Predecessor focused regression binary | 6 passed, 1 failed. Exactly 1546 of 4618 cases fail. First case is text `a` beside an empty code run, written as two literal backticks after `a` | `R/logs/base-body.log`, child 101 |
| Prototype focused regression binary | 7 passed, 0 failed, including F-X335 emphasis and F-X330 controls | `R/logs/fix-body.log`, child 0 |
| Fix space e | 354396 cases, 0 failures in each reader | `R/logs/fix-e-pulldown.log`, `fix-e-cmark.log` |
| Fix space s | 202512 cases, 14144 failures in each reader | `R/logs/fix-s-pulldown.log`, `fix-s-cmark.log` |
| Fix space r | 300000 cases, 9703 failures in each reader | `R/logs/fix-r-pulldown.log`, `fix-r-cmark.log` |
| Failure classification, both readers | Every s/r failure is the expected character and mark sequence with only code-marked `-` or soft hyphens removed. 0 undeclared failures | `R/logs/classify-cmark.log`, `classify-s-pulldown.log`, `classify-r-pulldown.log` |
| Mutants | All 13 actual mutants are RED against the verbatim body-test block, each compiled successfully and failed its test | Table below |
| Sample Markdown | All seven files byte-identical to the custody predecessor | `R/logs/samples-compare.log`, generator child 0 |
| Hash harness | 49 entries match | `R/logs/hash.log`, child 0 |
| Final restoration | Prototype SHA-256 is `0f7039256d6170775bc92ee5f65500a3055db142cf39ca1f55bc71faf0c35b1c` | `R/RESTORED.sha256` |

The focused binary command was `cargo test --locked --offline --jobs 2 -p rdocx --test regression_test -- markdown_adjacent_code_runs markdown_emphasis_reads fx203_markdown markdown_line_endings`. Sweep dumps used the exact `f337_space::f337_space_dump` test. Each dump was read by the custody pulldown-cmark example and cmark-gfm judge, with the latter limited to two jobs.

Mutants used an export-only test target, `f337_body.rs`, containing `use rdocx::Document` and the unchanged custody body-test block. This avoids thirteen relinks of the large regression binary. The actual full binary was run for both predecessor and prototype. Exact old mutant sweep counts were not rerun. Their historical results remain attributed to the designer, while the independent body-test results below establish the claimed discrimination directly.

| Mutant | Body-test failure |
|---|---|
| M1 | 61 of 4618 cases |
| M2 | Missing bold code owner-boundary exact form |
| M3 | 184 of 4618 cases |
| M5 | 1 of 4618 cases |
| M6 | 1033 of 4618 cases |
| M7 | 315 of 4618 cases |
| M8 | 3793 of 4618 cases |
| M10 | Missing two code spans separated by a space |
| M11 | Missing `a bc` code-span form |
| M12 | 196 of 4618 cases |
| M13 | 196 of 4618 cases |
| M14 | 73 of 4618 cases |
| M15 | Missing `a b` code-span form |

Each mutant's log, child exit and source hash are in `R/logs/Mn-body.log`, `Mn-body.exit` and `Mn.sha256`. No mutant survived. M4 is the predecessor, whose RED was reproduced separately. There is no M9 artifact.

The partial pass's source review, 32-shape probe and fixed-body observations remain historical evidence. Its missing r/e sweeps, predecessor RED, sample/hash observations and actual mutant discrimination now have independent executions. Whole final sprint qualification and composition with the later F-X335 microscope repairs remain pending. This report does not qualify that newer composition or approve a draft.

## Defects

None. No additional defect was found by this continuation.

## Smells

### S1, the declared complex-field projection exclusion omits positional tabs

`~/rdocx-temp-custody-20261112/s961-f337-design-1/F-X337-design.md:66`, `:121`, `:167`, `:283`, and `crates/rdocx-oxml/src/text.rs:10007`.

The interrupted pass reproduced a positional tab disappearing inside plain and code-styled complex field result runs. The shared `CT_R::content_text` projection drops it before the Markdown writer, as it drops the two hyphens. This continuation confirms that the declaration still names only the hyphens. The judges compare non-whitespace characters, so the matched sweep counts do not establish tab preservation.

F-X349's backlog text now explicitly includes the positional tab at `docs/hld/14-development-backlog.md:9748`, so the routing part of S1 is addressed. Revision 2 still needs its A10, Q-F337-4, evidence limitation and HLD qualification reconciled with that disposition. Keep the actual projection repair in F-X349. Do not report the whitespace-blind sweep as proof of preserving tab or break characters.

### S2, the omitted-axis text contradicts the complex-field code contract

`~/rdocx-temp-custody-20261112/s961-f337-design-1/F-X337-design.md:212`.

The paragraph says code in a complex field result remains text before and after the plan. Rule 7, A9 at line 166 and the prototype instead make it a code span. M14's actual RED confirms the behavior is intentional and discriminated. Remove or rewrite the stale revision 1 sentence.

## Nitpicks

1. `~/rdocx-temp-custody-20261112/s961-f337-design-1/F-X337-design.md:125` and `:283`. Dependency readiness still calls F-X335 pending at design review, and Q-F337-4 still says open and routed to the INT. F-X335 is under implementation, and F-X349 already owns the projection repair. Update the draft's current-state wording without rewriting historical observations.
2. `~/rdocx-temp-custody-20261112/s961-f337-design-1/F-X337-design.md:192` and `:230`. The text calls M1 to M15 all thirteen mutants without explaining M9's absence. M4 is the predecessor and no M9 artifact exists. Explain the retained numbering so the reader can reconcile the thirteen rows and executions.
3. `~/rdocx-temp-custody-20261112/s961-f337-design-1/F-X337-design.md:34`. The bold joined-code form carries a stray trailing double space inside its code markup.

## Checked and not found

No additional defect, smell or nitpick was found. The join rules, raw-text padding, empty-run behavior, page-break control and code-style field projection remain consistent with the chosen revision 2 contract. The thirteen body-test mutants all discriminate their intended wrong implementation. The new evidence introduces no source, tracker, plan or baseline changes.

Revision 3 must reconcile the two smells and three nitpicks, then re-pin to F-X335's integrated provider before implementation. Final sprint sweeps and the separate F-X349 repair remain due. This completes the review pass and returns control to the integrator.
