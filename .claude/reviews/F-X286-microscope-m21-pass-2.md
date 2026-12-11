# F-X286, microscope, overlay m21, pass 2

**Verdict**: 0 defects, 0 smells, 2 nitpicks.

**Reviewer**: Codex, independent agent `/root/contract_337`, on 2026-11-14. This is the continuation of the interrupted m21 pass 2. The earlier review remains unchanged at `~/rdocx-temp-custody-20261112/s961-f286-rebuild-1/reviews/F-X286-microscope-m21-pass-2.md`. Its author is not represented as this reviewer.

**Reviewed scope**: the m21 remediation of m19 and m20 pass 1, with independent execution of the controller missing from the partial pass. The full overlay has thirteen owner files. Against m20 its owner-code delta is one Native receipt literal, one insertion and one deletion. The custody scripts and patch encoding changes are the other remediation inputs. This continuation consumes the earlier attributed patch and supplement review, inspects the current script checks and recorded findings, and supplies its own required controller execution.

`C/` below means `~/rdocx-temp-custody-20261112/s961-f286-rebuild-1/`.

## Authenticated identities

| Item | Actual identity |
|---|---|
| Worker | `work/f-x286-claude`, clean HEAD `56a406212d5ad71c9a39a7a357906435bbbb9406` before and after the run |
| Overlay | `/private/tmp/rdocx-s961-f286-claude-overlay` |
| Patch | `C/overlay/PRIVATE.rebuild-m21-microscope-m19-m20-remediation.patch`, SHA-256 `ab1c4906de9070259cb7ad38a09a31536b5bb404455ccead1e0b5b1e0607c8f2` |
| Base record | `C/overlay/BASE.json`, SHA-256 `3635121922b2008d8acee45dc49c3a7143d4b7f96e2cb2cc1245e3942274bc09` |
| Controller 10.1 | SHA-256 `7863b18db942b96d29a005e035fcd4d9f1e4fdc8c429b73eb620043a51eaf301` |
| Recorder shell | `C/scripts/m12_cmd.sh`, SHA-256 `c1430dea6af8fc62e58edb34814ca18bf2bd049a2350049c106eb7f52cba688a` |
| Recorder Python | `C/scripts/record_run_cwd.py`, SHA-256 `bcae8e626fd32b58cc5d9d3b0f4fb178c7c0f58186f4aa27a093dae2fa5150fb` |
| Exclusive target | `/private/tmp/rdocx-s961-f286-claude-1`, used only for this overlay tree |

Before execution, an independent `overlay_identity` check authenticated every one of the 4942 tracked files and all thirteen owner hashes against the clean worker plus the pinned patch. The controller repeated that check in its own record. No owner source, profile or configuration was edited. The emitted test profiles retain opt level 0, debug assertions and overflow checks.

Read inputs were the sprint handover, story `HANDOVER.md`, `M19-RESULTS.md`, `M20-RESULTS.md`, `M21-RESULTS.md`, `STAGE2-FINAL.md`, the applicable canonical F-X286 contract and clarifications, the partial review, current controller and recorder, the base record and cited evidence. Historical held-worktree references were read only as custody prose. No held worktree was accessed.

## Independent controller execution

The ledger had 584 records, highest run 586. Run 587 and its output paths were unused before execution. The reviewer reserved that run and launched:

```text
F286_RUN_BASE=56a40621+overlay-m21-codex-independent-microscope-pass2
C/scripts/m12_cmd.sh 587 <independent microscope label> -- python3 C/scripts/f286_controller.py --attempt 587
```

The actual command arguments and environment are in the appended `C/RUNS.json` record. PATH begins with the 1.97.1 toolchain and pinned oracle bin. `RUST_MIN_STACK=8388608` and `PYO3_PYTHON=/Users/atulsharma/.local/share/uv/python/cpython-3.12.13-macos-aarch64-none/bin/python3.12`. Every controller Cargo build uses `--locked --offline --jobs 2`. Every semantic child runs as a fresh process with its own frozen-input root. Six successful Cargo builds identify the actual binaries, which are hashed and rechecked before use.

| Observation | Actual result |
|---|---|
| Recorder child | Exit 0, from 2026-11-14 13:35:02 UTC to 13:37:41 UTC |
| Outcome count | 72, comprising 48 pass, 18 pass with exact expected caught panics, and 6 builds |
| Controller verdict | `complete: true`, `failures: []` |
| RED receipts | 143, every receipt has one armed selector and matches its table |
| Mandatory identifier receipts | 761, checked against the controller's required shape |
| Sources and inputs | Every per-child owner guard and frozen-input guard is true. Recorder source hashes match the controller owner hashes |
| Nonxml supplement | Both pinned payload hashes match |
| Nonxml receipt order | Each child prints exactly admission, replay, replay, validation, refusal |
| Two-run section 7 controls | Both GREEN legs and both RED legs hold under Normal and BindingPieces |
| Restored legacy receipt literal | Six stderr receipts carry `same_owner_checked_fullfallback_and_saved_equal: true`, from Normal split and the five P1-retired endpoint children |
| Recorder integrity | Exactly one run 587 record is present, and its log SHA-256 matches the actual log |

The durable result is `C/batch3/controller-587/CONTROLLER.json`, SHA-256 `ef2ffc115530f4c74d4b155aaf80d84fb70a65527fd81ab60762b49d9516b225`. Raw output is `C/logs/run-587.log` and the per-child logs in that controller directory. The base record, controller and owner sources retain their authenticated identities after execution.

This supplies the controller observation the earlier partial reviewer did not complete. It corroborates the recorded m21 receipt and two-run checks on this exact source. It does not relabel that earlier interrupted attempt as successful.

## Defects

None. No additional defect was found within this continuation.

## Smells

None. The prior m19 and m20 pass 1 smell remains closed by the literal restoration and its actual independently observed receipts.

## Nitpicks

### N1, the original negative-control log does not establish the filesystem claim

`~/rdocx-temp-custody-20261112/s961-f286-rebuild-1/logs/run-582.log:1`.

The log contains only the traceback ending in a missing original subject. It does not record that the final output directory is absent and only the partial directory remains, although the run label and milestone record claim that observation. The prior partial reviewer reproduced the behavior independently, so this is an evidence-recording nitpick rather than a product defect. It remains for INT remediation. The controller rerun does not exercise or repair that original log omission.

### N2, the minimal historical patches are not pinned by an identity record

`~/rdocx-temp-custody-20261112/s961-f286-rebuild-1/overlay/BASE.json:135` and `:149`.

The history entries still name the old m19 and m20 patches. The regenerated minimal patches, hashes `296995f1` and `6b491656`, are named only in the milestone table. The controller checks the current m21 patch, not those two alternative encodings. The partial review's manual byte-equality checks remain attributed evidence, but there is no machine-consumed identity pin for the minimal encodings. This nitpick remains for INT remediation and is not refuted by run 587.

## Checked and not found

- Correctness and contract: the current receipt literal, all five P1-retired children, exact five-line nonxml checks and both two-run policies pass. No additional finding.
- Panics: all eighteen intentionally caught-panic outcomes match their exact expected messages and have successful child exits. No unexpected panic finding.
- OOXML: m21 introduces no XML writer change. The focused equivalence checks report no new mismatch.
- Tests: actual child exits, binary identity, raw logs, semantic outcome and source/input stability were inspected separately. A successful wrapper alone was not used as proof.
- Structure: m21 adds no product type, trait, generic, module or file.
- Shipping source: the private overlay and custody recorder remain separate from the ordinary product tree. No product-source change was made by this reviewer.

No NativeAll, PythonAll, RSS, timing, final full gate, new wheel, installed leg or shape/stray campaign was run. The final integrated composition, named final campaigns, deferred plan item 7 and HLD disposition remain pending as the handover states. The two retained nitpicks still require remediation under the user's zero-nitpick ruling. This review pass ends here and returns control to the integrator.
