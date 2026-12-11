# F-X337, code microscope, pass 1

**Reviewer**: Codex agent `/root/contract_337`, independently reviewing the INT implementation.

**Reviewed**: `--working` on `work/f-x337-codex`, Base `6ed1d07844d82087faac3deda1cf7b0b3c5531f8`, four tracked files, 487 insertions and 41 deletions. Diff SHA256 `8ec93e1bab5c3b9159796752c87e7c034c330cd43dc586659fdcbd87bf81bf94`.

**Verdict**: 0 defects, 0 smells, 1 nitpick. The standing user requirement of zero nitpicks is not yet met. No completion or final sprint acceptance is inferred.

## Defects

Zero defects found.

## Smells

Zero smells found.

## Nitpicks

### N1, the validator reference points at an unrelated chart paragraph

`.claude/plans/F-X337-design.md:50`

The cited `docs/hld/12-testing-strategy.md:5511-5513` describes Native Word's empty legend, rather than the claimed pinned cmark-gfm validator. The validator passage is at `docs/hld/12-testing-strategy.md:5526-5529`. The old design pin `2e681341` also has the unrelated legend text at the cited location, so this is not explained by the historical pin. Update this citation to the actual validator passage, preferably with its textual anchor.

## Scope and authenticated evidence

The four source hashes match `REVIEW-SOURCE.json`: product `b6398b97`, regression `7b35beb0`, plan `2bf88b58` and HLD10 `82fd4d4f`. The worker branch and diff were checked directly. All 190 retained files match the durable `s961-f337-impl-1/codex-final-1/SHA256.json`. This includes the actual raw logs, rejected attempts, mutant sources, matrix instrumentation, receipts and source restoration records. The pending string in the early source freeze is historical. The later progress handoff and completed command logs supply the actual scoped outcome.

The approved contract, HLD10 and HLD12 passages, F335 dependency clarification, progress notes and prior design review were read. Product review followed `Marks`, `push_inline`, `is_code`, `code_text`, `code_span`, `collect_run_pieces` and `render_inline`, then their body, field and other paragraph consumers. The Native `Document::to_markdown` entrypoint is exercised by the committed regression. Python, WASM and CLI delegate to that entrypoint, with no separate code-span policy added here. Heading, list, quote and table postprocessing remain the existing consumers. Their F330 controls are retained rather than claimed as newly exhaustive coverage.

The original body block is byte equal to custody `body-test-block.rs`, SHA256 `e763f9af4446d5606f87b79644d19ee9c333870c3d305aa619361e9ded6673bf`. Its assertions inspect every non-whitespace character, marks and code bit across 4618 cases, and check named exact forms. The added seven-case test compares the complete Markdown string, including positional tabs, soft hyphens, special and literal no-break hyphens. It does not replace its exact tab assertion with the whitespace-blind reader.

Actual claim-Base RED is six controls passing and the new body failing on 1546 of 4618 cases. Fixed GREEN is seven tests. The later exact guard has its own actual Base RED and fixed eight-test GREEN. Earlier compilation failures remain invalid semantic evidence. Thirteen named mutation artifacts are actual semantic RED, M4 is the predecessor itself, and no M9 execution is claimed. M16 and M17 separately fail the exact character guard after the fixed control passes. The corrected input audit preserves its earlier mistaken assumption and identifies the one blank-line test insertion difference without promoting that discarded audit.

The 47-command current-provider matrix completed with actual exits zero. Inspection of the retained instrumentation confirms that projection metadata marks only the character ordinals of no-break or soft hyphens in code cores of complex field results. Raw TSVs remain separate from qualified TSVs. The fixed raw losses are still 14144 and 9703 in spaces s and r, with zero raw losses in e. Both readers have zero remaining qualified failures. The metadata does not qualify positional tabs or ordinary literal U+2011. This supports the approved local gate, while F349 projection repair and final integrated sweeps remain pending acceptance.

Scoped logs record HTML 15/9/1, library 26 and regression 45 passing, strict Clippy, formatting, prose and adapter checks passing, 49 unchanged hash entries and seven unchanged Markdown samples. Initial CLI 128/1 is retained separately from isolated one-test and full 129-test passing reruns. Its pre-existing closed-stdout race is registered as F356/Q72. The initial sandbox-denied hash attempt stopped before generation, and the authorized retry passed. Consolidated receipts explicitly describe their reconstruction after execution. This is not a first-pass full-green claim.

## Independent challenge

The reviewer created `/private/tmp/s961-f337-micro-code-pass1/tree` from the exact Base and overlaid the four authenticated files. `REVIEW-INPUTS.json` preserves inputs. The new target `/private/tmp/s961-f337-micro-code-pass1/target` belongs only to this export. Before Cargo, explicit manifest, cwd, workspace root and target directory were authenticated. The command was `cargo run --manifest-path /private/tmp/s961-f337-micro-code-pass1/tree/Cargo.toml --locked --offline --jobs 2 -p rdocx-html --example fx337_review_probe`, with the pinned Rust, oracle and Python paths, stack 8388608 and DEV/TEST opt-level 1. This is semantic evidence only.

Eight actual public `rdocx_html::to_markdown` cases vary HTMLCode on the field begin run, code versus plain result, and isolated versus adjacent code runs. They challenge whether the early code branch drops a styled complex-field container or merges plain result text into code. Parsed field containers have no inherited begin-run properties. All eight exact outputs match expectations: plain `c`, code `` `c` ``, adjacent `` `a`c`b` `` or joined `` `acb` `` as appropriate. `WITNESS.json` records all outputs and the exact comparison. The probe source SHA256 is `bff972faa056e864a913d88265d7810320966497734cc85fbe3c68044469c6d1`, successful log SHA256 `1ae2a69c9a80a786b477bd06495709288bb7756d962632a934a68c82c21a353f`, executable SHA256 `141c2143a00fc798a23d2de841e2309a8adaf08f17b0f10b03088b541a286718`, actual child exit 0. An initial scratch probe compile error from a missing Arc dereference is retained separately and receives no semantic credit. No worker source changed.

## Not found and remaining gates

Correctness, contract behavior, panics, OOXML handling, test discrimination and structural rules yielded zero product findings. No new outside finding was confirmed. The change introduces no public API, module, dependency, trait, generic or baseline rewrite. Raw OOXML persistence and schema order are not changed by this Markdown-only writer change.

This review does not discharge F349, final native/Word sessions, NativeAll, PythonAll, final RSS/timing, hosted CI, the three-host union or other final sprint riders. No broad suite or native oracle was rerun by this reviewer. Return ownership to the INT for the separate citation correction and the next independent pass.
