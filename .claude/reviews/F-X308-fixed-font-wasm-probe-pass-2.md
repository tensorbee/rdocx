# F-X308 fixed-font wasm probe, affected pass 2

Preparation author: Root. Independent reviewer: cell_picture_review.

Verdict: 0 defects, 0 smells, 0 nitpicks in the D1 successor. Prior review and original frozen candidate remain unchanged. This closes the source guard finding, not an unperformed compiler/wasm/font result.

Authenticated all four members and all 98 unchanged source/tool/dependency pins at `/private/tmp/s961-fixed-font-wasm-probe-2`. Manifest SHA256 `1688f88d7b3631eed557e1a823fc6a702372363a861635f3ce79457031adf074`. Runner SHA256 `295f4df3f3d4c199b00432de9918f1b15765d0684f90dcdd0e9874b3f4769a51`. probe.rs and INPUTS.tsv are byte-exact to pass1. The complete runner delta and preparation metadata were read.

## Defects

Zero remaining in the affected scope. D1 is closed statically: `/private/tmp/s961-fixed-font-wasm-probe-2/run.js:15` compares the actual signed -1n sentinel. The checks at `:9` to `:10` exercise both invalid ordinal32 and invalid kind4 before the original loops. Unchanged probe.rs39-40 returns before allocation/decompression on both paths. Their exact refusal booleans are included in the output at run.js23. An unexpected acceptance throws and exits3 rather than entering the declared cohort.

## Smells

Zero.

## Nitpicks

Zero.

## Applicability and retained limits

The valid 32-by-four loops, packed status/count decoding, full acceptance expectation, no-import check and exception handling remain byte-exact apart from the corrected guard and inserted checks. The two new calls are selector refusals, not additional decoder calls. The unchanged 128 valid calls retain their original exact fonts, altered-input kinds and decoder predicate. No old result is relabelled or favorable retry claimed.

PREPARATION.json changes the explicit Rust source/output and Node paths to the fresh successor directory, preserving the same compiler target/options/rlib identity and all 98 pins. It adds only predecessor/remediation/invalid-call metadata. Actual compiler success, fresh wasm artifact identity, Node child exit and raw rows/import list remain required future execution evidence. Pass1's unaffected source assessment remains applicable without renewed whole-probe independent credit. All shipping, target, integration, output/memory and final F308 gates remain pending.

No compiler, Node, wasm, product, decoder, parser, test or measurement was run. Only this private review file was written. Review pass ended.
