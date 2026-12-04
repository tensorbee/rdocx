# F-X387 Source118 facade applied microscope pass 59

## Verdict

0 defects, 0 smells and 0 nitpicks in the affected Q2267 repair. The validation-only render now discards its numeric suffix before old Result propagation and the old proofing-mark allowance. Q2267's static implementation issue from pass 58 is resolved in this frozen prefix. Runtime qualification remains separate.

This is an affected review of the repair and its one new control. Pass 58's unaffected analysis is reused. Native restored-leaf, body-cut, host and final publisher integration remains explicitly pending, with no whole-Q2262 or feature acceptance.

## Frozen basis

The first input was `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1-Q2267/HANDOVER.md`, 1241 bytes, SHA-256 `e2d90c18667e1c03ace9891e2c4ff18ac72aa1915f1d6729584b74dc95de2ef1`. All 19 actual members of its array manifest were authenticated. Manifest SHA-256 is `963f4101257b95ffa0bf0db33ec9105d23c7fcb64a3ee79c729df52fba708325`.

| Alias | Frozen file | Bytes | SHA-256 |
|---|---|---:|---|
| C | `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1-Q2267/comparison.FINAL.rs` | 4691167 | `04a70719f01f62216d895cac90c7814801b429c2fcf5e461b7a16a43fc05877c` |
| R | `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1-Q2267/revision.FINAL.rs` | 473206 | `c7c202af076c48418d42e6d77fd2f6e2cc10b5c9fc416df5c5a0ec0b5b6f2488` |
| P | `.claude/scratch/F-X387-Source118-Q2262-implementation-20261203/FACADE-PREFIX1-Q2267/progress.FINAL.md` | 450905 | `e29b6b0684ec969a0e2687d780a97464a08b0bce214e970a31cb9ff7ea6a5318` |

C and R citations expand to those exact immutable paths. The source beforeimages, finite forward/inverse deltas and preservation statement were inspected. The adopted canonical contract remains `22328fbc`.

## Affected checks

At `R:5707`, the validation-only child render records the current optional numeric suffix length. The actual old render still runs once at `R:5708`. The repair then discards only that numeric suffix at `R:5709`, before `rendered?` and before the original nonempty-content/proofErr decision at `R:5710`. Thus a returned old error retains its priority, while a permitted proofing mark cannot enter a selected parent transcript.

The repair does not toggle semantic `discarded`, replace the render, clear resolved IDs, alter leaf updates, skip the old refusal, or change actual output assembly. Existing paragraph-property validation retains its original route at `R:5702`. The before-table parent continues through the unchanged actual old validation and surviving table emission. This fixes the precise discarded-output ownership gap rather than treating discarded bytes as generated output.

The reused `discard_suffix` at `C:16920` truncates only an available valid suffix and retains capacity and reached-work accounting. It does not restore counters, allocate another capture or turn None back into Some. If the actual child render has already lost metadata, the discard leaves it unavailable. An invalid suffix cannot become a successful partial receipt.

The new existing-module control begins at `C:53871`. It uses the actual resolver with Accept/Ids and a selected removed paragraph mark before a retained real table. Both Empty and paired Start/End proofing marks are exercised. Some and None compare the full returned bytes, resolved count and mapped-leaf vector. Independent expected output removes the whole known input paragraph, while the successful receipt must contain nonempty copies at least as large as the retained table. Every copied interval is checked against actual bytes and must exclude the discarded paragraph. The added old-content case requires the same old refusal and no successful returned capture.

The control is a genuine positive selected-output witness for this defect. It does not rely only on pending metadata, equal output length or source identity inferred from payload equality. It also does not stand in for the pending whole Native pipeline.

Independent comparison of the test modules confirms all 294 preceding comparison logical tokens remain exact after removing the explicit additive Q2267 block. All 41 facade test-module bodies are byte-exact. The product facade delta is confined to the precise numeric checkpoint/discard around the original validation-only render. No other product branch is changed by this repair.

## Verification limits and findings

This reviewer performed no Cargo, runtime, formatter, target, process, controller or held-tree action. The four facade controls remain unrun by this pass. Root owns their fresh LIB/CAT/BODY batch. Static review completion is not a runtime pass, Source proof, provider acceptance or completion of the downstream Q2262 work.

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

END.
