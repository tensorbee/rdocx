# F-X362 canonical first-public Source, pass 2

## Verdict and independence

0 defects, 0 smells, 0 nitpicks in the bounded restart2 diagnostic Source.

I authored neither Source2, its original inert Source1 nor the adopted documentary boundary patch. This is an independent static Source assessment, not a type/compiler result, actual observer-purity result, product repair, full implementation microscope or provider completion.

P denotes `.claude/scratch/S96.1-restart-20261116-1/F362-canonical-source-restart2`. W denotes the separate durable export `.claude/scratch/S96.1-restart-20261116-1/F362-canonical-work-restart2`. Source citations below use the frozen P/AFTER-document.rs, whose complete bytes match W/crates/rdocx/src/document.rs.

## Scope and evidence checks

Read the complete HANDOVER first, then SNAPSHOT, SCOPE, INPUT-PINS, CATALOG, all531lines of SOURCE.patch, entire PREDECESSOR-DELTA, OWNED-EDITS/INVERSE, the actual caller/callee and unchanged C0/C1 case. Also read the entire actual Source1 assessment00458bedc8284fce94f27fd19846ac08b177ef2d163dd9545d36fbbcd9007025 and actual canonical-runtime classification1. No authoring/audit/project/controller script was executed or imported.

Reviewed HANDOVER SHA256 `abf2cee45f4d05f759520c88f0f40266acf94eb87be75c863f27464df00600d6` and manifest `5d52f99a655dd4eaf821eaa239533054a1b05dbfffdec0e7b8f7fa67031169ac`. Read-only hash checks authenticated all21manifest members, all15INPUT-PINS members, all5120exported tracked files and all358compiler-input hashes, with no hash mismatches. The actual export path set exactly matches its5120catalog paths. Working Native document.rs matches complete afterimage06ac9c3ac30b84ee7caeca5fff6aa73781cde7608a875c49dfcb00191e1d0ec7. Before file is complete6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87.

Independently removed all16unique owned afterimages in reverse order in a read-only stream and recovered the ENTIRE6ba15d67 hash. Removing only the last new hunk recovered ENTIRE Source1ae50e9a265ce50241814b4ceefc2e74a8ef88e8bf570b33ef548cb7a78ad79f1. The original15owned edit records are equal to Source1 after JSON key-order normalization. Actual Source1/Source2 whole-file diff contains only that one new production boundary, outside every test body. Both files contain755test attributes, so all754old bodies and the same one Source1 C0/C1 body remain byte-exact, not merely label-equivalent. P/OLD-TESTS-EXACT.json records the same755body contract and unchanged case hashf6c89ba17d32dd874116fbae70a540eab789dcb3d2f9f0390c4b28fdd7c39a2f.

P/BASE-ROOT-TRACKED.json and BASE-EXPORT-TRACKED.json compare byte-exact. Before/after tracked catalogs differ only in Native document.rs bytes/hash/mtime, with no changes to the other5119hash/size/mode/mtime records. Before/after compiler catalogs have358members and differ only in that same document.rs hash, leaving357other inputs exact. These catalog comparisons and actual export hashes are independent checks. This review does not claim an additional exhaustive live stat/mtime authentication of every path or a compiler/config execution. Root's full authentication remains separate.

The metadata Base is honestly captured as HEAD6ae1937aca237cb099d021e746af5034737c96f6 on sprint/s96.1, DIRTY metadata, at P/SNAPSHOT.json:2 through :11. Captured status and diff show tracked plan/tracker amendments and untracked review/plan artifacts. Untracked artifacts are not silently included in the tracked export, and later canonical metadata is not called this snapshot. Compiler source remains the declared exact canonical Source1 base before instrumentation.

## New boundary, calls, error and borrow order

P/PREDECESSOR-DELTA.patch is byte-identical to adopted documentary patch0b6b50b34e69650634a44ecaa9bc2f6fdc16dd45cff72da53775ec871b20d5b0. Its only Source2-specific change is two primitive stage names around the actual MAIN prepare_template_source_programs_in call.

At P/AFTER-document.rs:53887, the enabled check precedes the added retained-source length and optional live reader Arc comparison. At :53896 the original function executes exactly once, with the original story and Some((writer.operation, source)) arguments. Its same Result is bound as prepared_roots. At :53900 a second enabled check precedes the success flag and root-length observation, with roots.len computed only from Ok. At :53909 the original propagation and roots.extend consume that same Result. No alternate success/error, second preparation, fallback, early return, installation or model mutation is introduced.

The actual callee remains P/AFTER-document.rs:19516. Its existing scans, scoped compose/finish work and returned owned program roots remain real fallible work. The new Arc::ptr_eq observes only the currently borrowed retained main and an optional already live reader Arc. It neither clones/retains a payload nor upgrades a Weak, reads a registry, adds a source lock or installs reader_source. The result observation borrows the existing Result briefly for scalar diagnostics before consumption. There is no observer tape borrow across the preparation call, its existing errors or owned result consumption. Rust privacy/lifetimes/borrows and actual drop behavior remain compilation/runtime obligations, not statically certified results.

The preexisting flush Result still propagates at P/AFTER-document.rs:53877 before original_part is cleared at :53878. Source2 does not move that failure after the new preparation or skip any old producer. The original15hooks, actual reader/factory/Field/preparation calls and error positions remain exact Source1 bytes outside the added boundary.

## Disabled and enabled observation scope

The gate and tape remain cfg(test) at P/AFTER-document.rs:59268. Each new caller checks enabled before length/Arc/result diagnostics. The helper checks again at :59286 before taking its short mutable tape borrow at :59289. That borrow contains only primitive JSON construction/append. It cannot contain the actual preparation, Source lookup, writer, callback, registry operation or producer. Diagnostic allocations are real observer costs, without resource credit or a performance claim.

The tape retains only static stage names and optional bool/usize facts. P/CATALOG.json explicitly declares inventory.main.programs.before as retained length and optional same-live reader Arc equality, and inventory.main.programs.result as the same call's success plus roots count only on Ok. These are two new stage kinds, not a predicted runtime event count or an assertion that the new boundary will execute a fixed number of times. The new catalog preserves lower cfg UNAVAILABLE, current installation UNKNOWN, reuse eligibility UNPROVED and exact lower leaf UNKNOWN at P/CATALOG.json:72 through :77.

Arc equality/inequality, source length and root count are diagnostics only. They do not prove current installation, reader/model/source pairing, origin, frame ownership, sufficient reuse or permission to skip a factory. No Source API, lower reader bridge, predicate, role, credit, quota, carrier implementation or borrowed Program/Item repair is present.

## Unchanged first-result and held-state discriminator

The exact unchanged selector is document::tests::f362_current_canonical_no_tag_page_first_ingress. Its independent physical202/PAGE/cached7 premise remains at P/AFTER-document.rs:59304 through :59332. Each C0disabled/C1enabled schedule opens a fresh rendering document and captures the same model/footnotes/identifier/package-parts setup before enabling the tape at :59335 through :59351. No public preparation or cache-prime read is inserted before first render_template_versioned(Null,1) at :59353.

The first Ok/Err/Panic is captured at :59358. Four held observations follow at :59368 before any later public read/save/inventory. Those exact facts are model Arc, footnotes Arc, identifiers Arc and package.parts names/bytes, not a certificate over every OPC relationship/content-type field or every note family. Tape is taken and disabled at :59379 before printing each row. Both actual rows precede the C0/C1 equality/purity assertion at :59393 and the desired actual Ok(count0) requirement at :59398. A refusal remains failure rather than being repinned to a passing diagnostic result.

Source1's actual runtime remains historical: both schedules returned the normalized-result/preflight-work error, C1 had41events, the four held booleans agreed and the desired count0 assertion failed with actual101 after both rows. Source2 does not overwrite that result or inherit its runtime purity/admission evidence. No new event count, causal lower leaf, source payload identity or future Ok0 is inferred. A successor controller must explicitly adopt this Source2 catalog/schema and retain actual rows, missing stages and first errors.

## Remaining gates and return

0 defects. 0 smells. 0 nitpicks.

Source2 remains UNCOMPILED/UNEXECUTED. Static hashes/inverses and observation ordering do not prove Rust types/privacy/borrows, formatter results, fixture admission, C0/C1 purity, actual root count, public behavior or current installation. The future restart2 target was treated as a literal only and was never read, statted, created or probed. No actual Source mutation, target/runtime access, import, project script, test, Cargo, policy, formatter, cleanup, status or commit occurred. Only this review report was written.

Root full authentication and a separately pinned, assessed successor controller plus explicit execution grant remain required. The proposed ceiling remains check/conditional build/list/one exact case, not execution authority. All A1-A12/B1-B4/all18, physical202/SAMEreaderArc/factory0, actual borrowed Program/Item repair, genuine LOCAL/provider checkpoint, meaningful mutants, scoped/HLD/full microscope and original Source/resource/installed/native/Word/hash49/CI/SemVer/F286/final sprint obligations remain pending. No reverse dependency, completion, baseline change, push, merge, tag or publication follows. Review ends and ownership returns to INT.
