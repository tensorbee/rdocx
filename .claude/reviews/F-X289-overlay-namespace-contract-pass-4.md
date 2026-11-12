# F-X289, overlay-namespace-contract, pass 4

**Reviewed**: `/private/tmp/s961-f289-overlay-namespace-proposal-1/PLAN_AMENDMENT.md` revision 4, sha256 `7183ab7e9da3cabfab487478ab29025b769b2821ed38e80f1305e69b762808c1`, diffed against revision 3 (`PLAN_AMENDMENT.v3.md`, sha256 `b0457a5fd1f9ea7b1aa750da481c8e6542cd8ac6123d9d5ee87e49482fd9eaf5`) and against `F-X289-overlay-namespace-contract-pass-3.md`.

Capture evidence read:
- `/private/tmp/s961-f289-overlay-reference-1/REFERENCES.json`, sha256 recomputed as `f56803bd397d258b7342fe9f2ecfa94ce29ce11075afc468330da180dc5901db`.
- The four `*.stdout` and `*.stderr` files and the four `out/*.docx` packages in that directory.
- `/private/tmp/s961-f289-public-original4-preparation-4/attempt-1/RUNTIME_INPUTS.json`, `SOURCE.json`, `rdocx-cli` and `273-toc-merge0-styled0/first-rebuild.docx`.
- `crates/rdocx-cli/src/commands.rs:2097-2118` in the worker.

The only computation was read-only hashing of files and extracted ZIP members. No cargo, CLI, product code or test was run.

**Reviewer**: claude independent contract reviewer subagent
**Verdict**: 0 defects, 0 smells, 1 nitpick

## Prior finding status

| ID | Status | Evidence |
|---|---|---|
| S6 | Closed | References are now `word/document.xml` member digests, and the bridge compares extracted members. A failed bridge has a stated disposition: the other three inputs would need their own public pre-repair capture before any source change. The carrier receives the digests by reading `REFERENCES.json` at its pinned sha256 and checks each first-rebuild member before the repeat assertions. My re-hashing confirms the bridge (below). |
| N6 | Closed | The binary sha256 `9f174cba...331f` and source map `a69122c0...2288` are pinned in the contract. The amendment records the zero-mismatch recheck of 4674 files immediately before capture. My recheck today again finds 0 of 4674 rows changed or missing, so the worker tree was still pre-repair both before and after the 02:11 capture. The retained binary still hashes to `9f174cba`. |
| N7 | Closed | Fixture (d) now requires alias-qualified stop attributes or an empty tabs root, with the reason given. |
| D1, D2, S1 to S5, N1 to N5 | Closed in earlier passes | Unchanged in revision 4 apart from the N7 clause in A16. |

## Independent verification of the capture

| Case | Input sha256 = receipt = RUNTIME_INPUTS.json | out package sha256 = receipt | Extracted `word/document.xml` sha256 = receipt and amendment | stdout = receipt, stderr empty | Entries / bookmarks |
|---|---|---|---|---|---|
| 273-toc-merge0-styled0 | `ec775d44...21d6` yes | `a5278e21...408d` yes | `d17dcd90...89e2` yes | yes | 2 / 2 |
| 273-toc-merge1-styled0 | `85c1e1a0...6887` yes | `ede0f4b2...e619` yes | `6cec86d2...d8c9` yes | yes | 2 / 2 |
| 273-toc-merge0-styled1 | `1e8a6891...4f1a` yes | `3864d61f...56d2` yes | `e196ff91...3adf` yes | yes | 3 / 3 |
| 273-toc-merge1-styled1 | `c4144afc...73fe` yes | `d956444a...7f93` yes | `5db4a7ed...de26` yes | yes | 2 / 2 |

- **Bridge.** The retained Python `first-rebuild.docx` hashes to `a5278e21...408d`, and its extracted `word/document.xml` hashes to `d17dcd90...89e2`. That equals the CLI merge0-styled0 member digest. The bridge is in fact stronger than the amendment states: the CLI output package for merge0-styled0 is byte-identical to the Python package (`output_sha256` `a5278e21` in the receipt, confirmed by my re-hash).
- **Input identity.** All four input digests match both the live canonical-scratch input files named in `RUNTIME_INPUTS.json` and that file's recorded values. They are the exact inputs the public carrier consumed.
- **Argv shape.** The receipt's `argv_shape` `<cli> toc rebuild <input> --output <out> --json` matches the reviewed CLI contract `rdocx toc rebuild <file> --output <path> [--json]` (plan `.claude/plans/F-X289-design.md` callables section). The artifacts are consistent with that shape. Each stdout is the JSON form, which commands.rs:2102-2108 prints only with `--json`. The `output` paths equal the `out/<case>.docx` files. Each package has 10 members.
- **Counts.** The entry counts 2/2/3/2 match the plan's required title-set sizes, with the 3-entry set on merge0-styled1 as the plan states.

## Defects

None.

## Smells

None.

## Nitpicks

### N8. The receipt records the argv shape and a recheck flag, not per-case execution facts, and it lives only in /private/tmp

`REFERENCES.json` has `argv_shape` and `"source_map_rechecked_zero_mismatch": true`. It does not record the concrete per-case argv, exit status, pid or timestamps, and no capture script is retained beside it. The amendment's "exit 0" is still supported indirectly: `toc_rebuild` propagates any open, rebuild or publish error before printing (commands.rs:2099-2101), each stdout holds the success JSON and each stderr is empty. The preparation packets record these fields as `actual_children` rows (for example `attempt-1/FAILURE.json`), and the receipt is the only custody for four pinned A18 references. So it would be good to record them and to copy `/private/tmp/s961-f289-overlay-reference-1` into durable retained evidence before the successor carrier depends on it. This follows the same retention practice as the styles amendment, which requires Root to retain the reviewed packet (plan:497-499).

## Not found

- No digest in the amendment or the receipt disagrees with the files on disk. The amendment's 16-hex input prefixes match the full digests in the receipt.
- No source change happened between the pinned source map and the capture, by the recheck above.
- No new contradiction with A1 to A18, the hash expectation, the HLD placement, the riders, the worker acknowledgment or the F-X213 completion trail.
