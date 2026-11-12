# F-X299, implementation, pass 3

**Reviewed**: The composition of the pass 2 subject (worker diff cf11d0c2e784ecaa0da6028c6e14586709f68dbd3b16bc6cda16607308aebb9d) onto canonical sprint head 7d950f5a2b433371231f62025612948728563ca2, which integrates F-X296. The worker /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x299-codex is now at HEAD 7d950f5a with 12 dirty files. `git diff` hashes to 68080eaed517e8a1e911c6c49190cbfd9f31ab2ac040b3c4053df31c23d6810a, equal to /private/tmp/s961-f299-compose-1/COMPOSED.patch. The stat is 12 files, +1789/-429. `git diff --check` exits 0.

| File | Lines | SHA256 |
|---|---|---|
| crates/oxml-opc/src/package.rs | 4816 | 09c2a1451443861dc56f808341351ef5d54431f9c5de3292a84ed8cf617ac4f1 |
| crates/oxml-opc/src/relationship.rs | 2132 | f7a302e14e697df5fc4eb4bca7948fe8cfded58220f2acc5d2df67a0f5afd972 |
| crates/oxml-opc/src/signature.rs | 2682 | bad62c843e11fa989ac8f5508e70e9bcd215ce2ba70313ba1a35906001dc43d6 |
| crates/rpptx/src/embedded.rs | 1856 | 0a27afe6522860becf3b1341719377bac85f663d71014cc1fc57db51bbc699f2 |
| crates/rpptx/src/html.rs | 4015 | 6a5780600b4d8c218f96e2c2fdde25cb7b9f75919b71ebf649247113065ff4f7 |
| crates/rpptx/src/lib.rs | 46766 | 164f640a6ec1072b60fb2275878d71efb8a2effa0047917bdab00ef647fd078e |
| crates/rpptx/src/odp.rs | 1503 | f3eeb4aea74c400d26e352990a1d0c1c7bfe99c8bbf10b13ebf6f71cdfdfbb89 |
| crates/rpptx/src/pdf.rs | 8285 | afbaea066dba184cd05555bd272a405c14a3d5512c166649d8dfbe93502bdf8e |
| docs/hld/03-architecture.md | 3839 | 263f244acc9caba6d81d465b621b946a0eb573cb655d504f11bbbbe98487521c |
| docs/hld/04-opc-and-packaging.md | 2811 | a9c60850fd7a8cb543a13c7326e1dc2c59fb3d56e45d918c30d6380d7db25b03 |
| docs/hld/10-bindings-spec.md | 5506 | b230716eb1c5387b15f1b262250ce13b37836eb997269f1ad04ab71d6cf4ba72 |
| docs/hld/12-testing-strategy.md | 5503 | 74fedaa566f2fdc15854564578f9de4728852b9fdc43da1ba0559e743f126750 |

**Inputs read**:
- From /private/tmp/s961-f299-compose-1: RESOLUTION.md, COMPOSE.json, PREVIEW_STATUS.txt, WORKER_DIRTY.patch (cf11d0c2), COMPOSED.patch and runs/RUNS.json with every stdout and stderr.
- The worker plan F-X299-design.md.
- The F-X296 plan via `git show 7d950f5a:.claude/plans/F-X296-design.md` (328 lines), especially its K and R phase rules at lines 229 to 262.

**Reviewer**: claude independent microscope subagent
**Verdict**: 0 defects, 0 smells, 4 nitpicks

I ran no cargo, rustc, rustfmt or product code. Git use was read-only.

## Defects

None found.

## Smells

None found. S1 stays closed.

## Nitpicks

These are carried forward unchanged in substance, with line numbers refreshed for the composed file.

- N1 (retained). `crates/rpptx/src/lib.rs:33555`, PPT A6's 2-slide versus 6-slide axis rejects no plausible wrong implementation, because the old count was already size-invariant. The discriminator is the count at lib.rs:33590.
- N2 (retained). `docs/hld/03-architecture.md:3106`, "only after their last fallible step" overstates `append_picture`. That function keeps `self.owner_data_mut(owner)?` at lib.rs:12875, after publishing at lib.rs:12873 to 12874. The call cannot fail in practice, because `owner_data(owner)?` at lib.rs:12835 already validated the owner.
- N4 (retained). `.claude/plans/F-X295-design.md:332` still describes one nested package clone, while the predicate expects `[0, 0]` at lib.rs:44129.
- N5 (retained). `crates/oxml-opc/src/signature.rs:2555`, `changed_work[0] == 2` would also hold for an implementation that never skips, whenever `HashMap` order visits `/word/other.xml` (signature.rs:2519) first. The skip is still pinned deterministically by the package.rs tests.

N3 stays closed.

## Not found

1. **relationship.rs keep-both ordering (challenge 1).** Composed relationship.rs:152 to 158 holds the F-X299 cfg(test) block, with both thread locals and the closing brace intact. It is followed at 160 to 179 by F-X296's doc-hidden `RelationshipLookup` and its `get_by_id`, then by `impl Relationships` at 181 with `try_lookup`.
   - **The views cannot touch the leaf.** `RelationshipLookup` holds only `&'a Relationships` and a borrowed `by_id`, so it cannot write `items`, `next_id` or `source`.
   - **Duplicate refusal is intact.** `source` is still assigned only at relationship.rs:213 (`None`) and 285 (`Some`, after a successful `from_xml`). Duplicate refusal remains at 244 and 257.
   - **Counter writes are test-only.** The `next_id` assignments at 1212, 1301, 2101 and 2121 sit inside `mod tests`, which starts at 1135.
   - **The skip and root check are unchanged.** `is_as_read` (836) and `validate_ids` (859) are byte-identical in the diff. `validate_graph` at package.rs:1240 to 1254 keeps the root `validate_ids`, the map and content-type identity checks and the per-set skip. Its callers are still `reread` (851), `serialize` (1201) and `create_signature` (signature.rs:195).
   - **The uniqueness proof is unaffected.** F-X296's collision-local allocation changes no constructor or source path. A counter difference can only make `is_as_read` false, which runs the full check.
2. **The five rpptx production hunks (challenge 2).** Each resolved site keeps the reviewed F-X299 detach statements in the reviewed order. The F-X296 `None` arguments are canonical context lines, not F-X299 changes.

   | Hunk | Composed lines | Site | Reviewed statements kept, with F-X296 `None` reads |
   |---|---|---|---|
   | 1 | lib.rs:6820 to 6821 | remove_custom_property | `required_part(&self.package, None, &part)` read, then `Arc::make_mut(&mut candidate.package).set_part` |
   | 2 | lib.rs:8466 to 8471 | apply_theme image copy | `required_part(source, None, &image_part)` read, then split media and package detach into `insert` |
   | 3 | lib.rs:8664 to 8668 | import_selected_master image copy | receiver media detach, package detach, then the `required_part(&source_package, None, &image)?` argument. Same argument order as reviewed |
   | 4 | lib.rs:8771 to 8777 | import_selected_master root edit | detach `set_part_rels`, `None` read, parse, detach `set_part`, `None` read of the master |
   | 5 | lib.rs:11570 to 11575 | copy_formatting_relationships image | `None` read into owned bytes, then split detach |

   No `Some` lookup was introduced at any of these sites.
3. **from_package_reusing (challenge 3).** `package` stays an owned local `OpcPackage` throughout the read phase (lib.rs:4212 onward).
   - **Lookups borrow only the owned local.** `package_lookup` comes from `package.try_lookup()` (lib.rs:4241). Every `package_lookup` and `presentation_id_lookup` occurrence lies between lib.rs:4241 and 4387.
   - **Both views are dropped before the wrap.** `drop(presentation_id_lookup)` and `drop(package_lookup)` at lib.rs:4386 to 4387 precede `package: Arc::new(package)` at 4389 and `media_store: Arc::new(media_store)` at 4390. So nothing borrows through an Arc, and no view can outlive or coexist with a `make_mut`.
   - **No hidden clone.** The package is moved into `Arc::new`, and the media store comes from `rescan` or `scan` exactly as reviewed.
   - **None everywhere else.** No `try_lookup` call exists in rpptx outside that phase. html.rs passes `None` at 725 and 1127, and the F-X299 html.rs diff is the same 14 lines reviewed in pass 1. This matches F-X296 plan lines 235 to 241: one view in the repeated read phase, None for outside-phase callers, and views dropped before the final package ownership move.
4. **F-X296 PPT test adaptation (challenge 4).** The only changes are `opened.package.as_ref().clone()` (lib.rs:33617) and `opened.media_store.as_ref()` inside the reformatted `earlier` closure (lib.rs:33625 to 33630).
   - **The same inputs as before.** The former yields the same owned deep `OpcPackage` the old code got from `opened.package.clone()`. The latter lends the same `&MediaStore`.
   - **Still an independent copy.** Each `open(package.clone(), ...)` still receives a private owned copy.
   - **The reuse check still means the same thing.** The staged arm's `Arc::ptr_eq` assertions against `opened` still depend on exact part-payload identity. The deep clone shares payload Arcs with `opened.parsed`'s package, as the old deep clone did.
   - **Nothing removed or loosened.** No assertion, input or flag changed, and the body after lib.rs:33630 is unchanged by the multiset check below.
5. **Diff identity (challenge 5).** I compared the per-file multisets of +/- lines between WORKER_DIRTY.patch and the current diff independently.
   - **Eleven files equal.** package.rs 177, relationship.rs 46, signature.rs 84, embedded.rs 44, html.rs 14, odp.rs 11, pdf.rs 3, and HLD 03 18, 04 13, 10 9, 12 14.
   - **lib.rs differs only by the adaptation.** The current diff adds exactly 7 lines and removes 2 relative to the worker diff, and nothing is missing. The 7 added lines are the new `as_ref()` package line and the 6-line reformatted closure. The 2 removed lines are the original `opened.package.clone()` line and the one-line closure. That matches RESOLUTION.md.
6. **Runs cover both features on the composed bytes (challenge 6).** I recomputed the hashes of all twelve files against each RUNS.json `changed_file_sha256` row.
   - **Runs 03 to 10 match the current files exactly.** Runs 01 and 02 differ only in lib.rs, as expected, because they predate the adaptation. Run 02 is the recorded E0308 failure.
   - **04.** check of oxml-opc, rpptx and rdocx with all targets exits 0.
   - **05.** oxml-opc with digital-signatures runs 16 named tests, all passing: the three F-X299 OPC controls, the signing control, F295's package clone predicate, six F-X296 package tests and five F-X296 relationship tests.
   - **06.** rpptx runs 14 of 14: all twelve F-X299 cases, F295's Presentation predicate and `f296_ppt_load_lookup_keeps_slide_master_order_and_errors`.
   - **07 and 08.** rdocx runs 18 `fx296_` and the remaining 3 F-X296 native controls, all passing. This also exercises Word over the shared OPC leaf.
   - **09 and 10.** All-features clippy with `-D warnings` exits 0, and prose_check reports 0 violations.
   - **Panics are expected.** The panics in stderr come from the existing `catch_unwind` sensitivity predicates, and every test outcome is `ok`.
7. **Everything from passes 1 and 2 carries over.** Pass 1 Not found points 1 to 11 and pass 2 points 1 to 5 still hold on the composed bytes. The F-X299 production lines are unchanged by composition, embedded.rs, odp.rs, pdf.rs and signature.rs are byte-identical to pass 2, and the only F-X299 test change is the F-X296 test adaptation reviewed above.

## Not completed

- No execution by this review. The receipts were read, not re-run.
- Not covered by any receipt: the full rpptx lib (corpus absent), rpptx integration tests, `--no-default-features`, the WASM check, Python binding consumers, the hash harness, `/verify` and the final union gates.
