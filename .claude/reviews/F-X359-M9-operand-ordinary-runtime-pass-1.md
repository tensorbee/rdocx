# F-X359 M9 operand ordinary runtime review, pass 1

Result: **0 defects, 0 smells, 0 nitpicks**.

Independent review of the completed generated-PAGEREF operand cycle. Retained bytes, compiler/artifact records, discovery, source premises and body logs were inspected. No source mutation, compiler, test executable or Git operation was performed. Separate F358 implementation/runtime work is outside this attestation.

## Source and artifact correspondence

All28 manifest members match their recorded hashes and sizes. Manifest SHA-256 is `b8f80402c2c0a1369718fd54c73a8e16e33f5a3918910e3d4aa2d5885bd40f07`. Independent complete-file reconstruction confirms one change to the existing generated PAGEREF escaping-call argument: selected bookmark becomes `CurrentChoice`. It reproduces Field123267ea from Field1c9f5ee0, and the inverse reproduces the full before image. Both patches match their reviewed preparation copies. Selected bookmark, hyperlink, allocator, placeholder.bookmark, standalone fields and test expectations remain byte-exact. Evidence: `.claude/scratch/F-X359-ordinary-M9-operand-20261120/M9-emitted-operand.patch:3`, `M9-emitted-operand.inverse.patch:3`, `before-field.rs:14810` and `variant-field.rs:14810` through line14820.

Both raw Cargo streams contain239 JSON records, end in successful build completion and contain no compiler diagnostic records. Their selected REG artifact objects equal their actual raw records and are nonfresh. Saved executable hashes authenticate as variant `21e7c6d0bcd8c6975f8383a47a507050848a0ecf0798372620f814443e7014fa` and restored `4c57c35237afb0e8ace2bc7ada5e5df3efdcf96b21d66b3ac4343e27fab6ba64`. Current producer executable bytes match the saved restored artifact. The overwritten target path is not compared with the historical variant hash. Evidence: `.claude/scratch/F-X359-ordinary-M9-operand-20261120/variant/compile-result.json:2`, `restored/compile-result.json:2` and each phase's raw `compile.jsonl:1`. Actual command metadata retains canonical cwd, pinned Rust, locked/offline/jobs2, dedicated target, stack8388608 and opt1 at each `compile-command.json:2`.

## Applicable baseline and actual first failure

The applicable unchanged-production baseline discovery/body/RESULTS/source-inventory members authenticate against their runtime manifest. The desired normal body passed through actual target layout, rebuild/save and later reopen/repeat on the same inputs. Its Q374 list-completion limitation remains disclosed and is not relabeled as this cycle's execution. Evidence: `.claude/scratch/F-X359-ordinary-variation-run-20261120/discovery-4.stdout:3`, `body-4.stdout:3` through line7 and `RESULTS.json:58`.

Variant exact discovery selects one normal test. Actual execution exits101 at regression_test.rs:426611, after both real layout targets report page1, successful public rebuild, first result save and marker/bookmark/standalone-field/external-anchor preservation. The failing saved-output signature is `Omega\t1`, TOC1, hyperlink FirstPhysical, PAGEREF CurrentChoice, against unchanged required FirstPhysical for both targets. This is the intended operand divergence rather than unresolved layout, missing placeholder or setup refusal. Evidence: `.claude/scratch/F-X359-ordinary-M9-operand-20261120/variant/discovery.stdout:3`, `variant/body.stdout:3` and `:4`, `variant/body.stderr:2` through line5 and the failed harness summary at `variant/body.stdout:12`.

The preserved normal source calls actual deterministic layout and inspects positioned TargetPage runs, not a supplied page map. It takes the first result save before parsing its generated signature. The later reopened document is constructed only after the failed assertion. Thus variant reopen/repeat receives no execution credit. Evidence: `/private/tmp/s961-f359-ordinary-source1/crates/rdocx/tests/regression_test.rs:426459`, `:426591`, `:426598`, `:426609`, `:426611` and `:426613`. The retained observable here is the real assertion signature and reached source premises, not an independently retained saved-package oracle.

## Actual restoration

Both before/restored inventories match all5567 current input bytes and sizes. Current Field equals the entire before image, and normal regression source remains unchanged. The earlier phase record explicitly records exact restoration and pending restored runtime before the intervening separate F358 lane phase. Later RESULTS records the actual restored compiler/discovery/body outcomes. This preserves that chronology without treating F358 activity as M9 acceptance evidence. Evidence: `.claude/scratch/F-X359-ordinary-M9-operand-20261120/BEFORE-INPUTS.json:1`, `RESTORED-SOURCE-INPUTS.json:1`, `restored/phase-input.json:2` through line10 and `RESULTS.json:14` through line20.

The separately built restored REG artifact positively discovers exactly one primary test and the actual body passes one, with2584 filtered out. It reaches the unchanged successful signature assertion and original later reopened rebuild, actual page resolution, full source equality and repeated signature assertions. Evidence: `.claude/scratch/F-X359-ordinary-M9-operand-20261120/restored/discovery.stdout:3`, `restored/body.stdout:3` through line7 and `/private/tmp/s961-f359-ordinary-source1/crates/rdocx/tests/regression_test.rs:426611` through line426619. No geometry control is selected or credited in this packet.

## Findings and disposition

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The packet supports this intended M9 saved-output operand kill and actual separately rebuilt exact-restoration recovery. Provenance ambiguity, premature failure stages and overbroad output/geometry claims were assessed without findings. No other variation, separate F358 result, complete Source/resource/performance/scoped/final qualification or full F359 completion follows.
