# F-X308 remaining dependency source audit, pass 1

Verdict: 0 defects, 0 smells, 0 nits in the finite source-fact packet. Root authored it. This independent review supplies no whole-F308 approval, implementation permission or executed segmentation/compression result.

## Custody

Reviewed the complete canonical scratch packet at .claude/scratch/S96.1-design-inputs/f-x308/remaining-dependency-source-1. Manifest SHA256 is 2f506a199d7f45dc758b13b60de7bd2e5cb653df9824b142739f10535eba1f78. REPORT.md is 253bc688c107f98a3d8d97f7fb95ced93d0d26051a396c5130d639343c24b615. SOURCE_AUTH.json is 1f77abac91b8489e185defe977f19ee824e24e7d87a1aeec55082e6584ae95a8. Both member lengths and hashes matched.

Independently hashed the four cached locked .crate archives for flate2-1.1.9, icu_segmenter-2.3.0, miniz_oxide-0.8.9 and miniz_oxide-0.9.1. Every digest matched the declared value and exact Cargo.lock checksum. Every six inspected source members matched its archive member, cached source, declared byte length and SHA256. The Cargo.lock hash matched 918faaaf6a2068b6233436eadc23dac2aa68a6d8670f1798b822baf88fda3d5a. Reading source-archive members was custody authentication, not running the dependency or product.

## Findings

Defects: 0.

Smells: 0.

Nits: 0.

## Checked source claims

- The two Japanese examples are genuinely different raw word-boundary contracts. Locked icu_segmenter-2.3.0/src/word.rs:282-287 describes auto's LSTM/dictionary selection. Its identical Japanese input has auto boundaries [0,15,21] at :299-310 and LSTM boundaries [0,21] at :369-381. The LSTM constructor explicitly warns about absent Chinese/Japanese models at :355-357. The packet correctly labels these as unexecuted primary-source examples, not current product failures.
- The actual product filtering is essential. crates/oxml-layout/src/font.rs:4143-4172 restricts accepted ICU word offsets to an interior boundary with ComplexContext on BOTH sides, unions UAX14 offsets and applies multilingual_break_allowed. That last helper at crates/oxml-layout/src/line.rs:1457-1464 rejects opening/closing/nonstarter positions. Raw ICU inequality alone neither proves nor refutes equality of final line opportunities, mixed-script state-machine behavior, shaped lines or renders. REPORT.md:18-26 keeps those unknown and preserves auto pending a real supported proof.
- Locked flate2-1.1.9/Cargo.toml:239-246 requests miniz_oxide version0.8.5 with allocation/SIMD features and no default features. The wasm-specific edge at :268-274 requests the same version interval. Under Cargo's0.x caret interval,0.8.9 is compatible and0.9.1 is outside that interval. The packet correctly declines to describe forcing0.9.1 as a compatible update.
- Changing the direct workspace miniz0.9 edge down to0.8.9 is only a candidate. Current Cargo.toml:134 and both lock entries preserve the actual different versions. Existing font-decoder host observations and F305 source proposals bind0.9.1. Their identities cannot be relabelled as0.8.9 or as WASM proof. REPORT.md:37-46 retains API/feature/target and byte/error reconciliation and only the actually invalidated future observations. It does not claim a resolver, build or algorithm-equivalence result.

## Scope retained

Current F308 draft SHA256 is 2a48204658d600be1a8e3ca3015d6a0d07527c504f0c138285d31453e23405f7. Additional current source identities read here are font.rs 15bf435cc1c9765c1e0f94656d04e1d9f25a16e16f2df0dcc832104dbc6651b5 and line.rs ee4795ba197620e4fac18033f3e84ae9749c940b06bfeb82eb969232e33289ea. These are source review pins, not producer or target execution receipts.

Exact final SA/mixed-script vectors, line/render correctness, the infallible fixed-font asset boundary, full feature/export/default/profile/allocator contracts, all-target dependency resolution, archive/package/typing/WASM gates and numerical/memory evidence remain open in their original scopes. No Q12 asset choice, dependency change, profile or public export change is approved here. No encoder, parser, segmenter, product import, Cargo, compiler, font decode or test was run. Only this private review file was written. Review pass ended.
