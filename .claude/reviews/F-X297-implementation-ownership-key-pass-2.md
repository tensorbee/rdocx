# F-X297, implementation-ownership-key, pass 2

**Reviewed**: uncommitted working diff of the frozen worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x297-codex`, branch `work/f-x297-codex`, Base and HEAD `44d5c373`. The whole diff is 18 files (14 Rust, 4 HLD), 1855 insertions and 671 deletions. This pass covers only `crates/rdocx-py/src/document.rs` (helper 11754 to 12286, Body key converter 5194 to 5207, piece and full conversion loops 5366 to 5380 and 6283 to 6297, projection 5392 to 5409, fx297 tests 20438 to 20797) and `crates/rdocx-py/src/table.rs` (PyCell::edit 2074 to 2152 and the five setters 2734 to 2843), plus the Native APIs they call. Worker map: SHA-256 of `/private/tmp/s961-f297-hld-completion-1/CURRENT_SOURCE.json` computed here is `a446be5cbbeb850f18d1dbd656c48b99d3782ace3fe9ce2af9322960b18af6bb`. All 4636 map entries were rehashed against the worker and match exactly, and `git ls-files` lists 4636 paths.
**Reviewer**: claude independent microscope subagent (continuation of an incomplete pass 1 by a different reviewer)
**Scope**: remaining items 3, 4
**Verdict**: 3 defects, 0 smells, 4 nitpicks

## Defects

### D1, the owned-decline join, mismatch and setter-error controls named by LOCAL gate 7 are never reached
`crates/rdocx-py/src/table.rs:2113`

The consumer accepts a returned table only when `current_related.is_none()`, `content_index_of_table(table) == Some(slot)` and `(row, cell) == (local_row, local_cell)` (table.rs:2113 to 2115). The approved plan requires "physical mismatch/refusal/related" controls (plan lines 211 to 212) and names gate 7 `fx297_owned_cell_decline_keeps_related_mismatch_and_first_refusal` for them (plan lines 309 and 316 to 319).

The gate 7 body at `crates/rdocx-py/src/document.rs:20540` does not exercise this join:

- Its "mismatch" leg is `fx283_complete_table_membership_compares_native_inventory_and_projected_cells` (document.rs:20545). That is a Native-free unit test of `word_block_owners` membership flags. It never runs PyCell::edit or the join.
- Its Related leg uses a header table whose `local_cell_route` is None, and it asserts that exact fact, `publication == [0, 0]` (document.rs:20558). No Native Some or helper false occurs, so the `current_related` conjunct is never evaluated.
- Its refusal leg is a conversion error raised before `edit` is entered (document.rs:20564). No control counts property callbacks on the direct Body path when a checked setter fails inside `direct_body_table_cell_candidate`. `fx283_property_validation_matches_fallback_and_preserves_other_edges` (document.rs:21408) checks only that the error surfaces and the bytes are unchanged. A regression that turned that Err into a decline and replayed the setter would raise the same error, leave the same bytes and pass every named test. The plan's rule that Err never authorizes replay (plan line 174) is therefore unpinned.

As a result, deleting any one of the three join conjuncts leaves all named controls green. Source reading suggests a mismatch can be built without seeding Source state, using the same direct Native mutation without a binding revision that the Body-key control already uses at document.rs:20757. Start from body `[p, T]` with a held cell handle on T. Mutate `inner` to `[T2, T, p2]`. The local proof survives because it binds only the package part Arc and namespaces (rdocx document.rs:7924 to 7934). The owner's stale slot 1 still holds T, so the Native candidate returns Some. The helper declines on `blocks.len()`. `content_index_of_table(0)` then yields 0, not 1. Today the correct full fallback applies the setter to T2 through `table_mut(0)`. Without the slot conjunct, the computed T would be committed at slot 1 and T2 would stay unedited. This construction was traced in source only and was not executed. A discriminating control should assert callback count 2, old-path bytes and held-handle outcomes for this mismatch, and callback count 1 with no fallback for a checked setter Err such as `set_border` size 97.

### D2, the Body-key amendment controls omit required cases and never compare stored values after splices
`crates/rdocx-py/src/document.rs:20782`

The plan's adopted amendment (plan lines 395 to 403) requires real controls for "all four original failed scenarios, direct fact mutation without revision, changed-existing versus cold context, partial/full/absent pieces, same-byte replacement, source failure, forms/reset, detached/local/suffix splices", with internal values compared directly and without unfingerprinting. The implementation provides `fx297_body_lookup_keys_cover_real_full_piece_and_projection_producers` (document.rs:20652), `fx297_body_lookup_keys_keep_direct_fact_context_and_publication_histories` (document.rs:20743) and a reused `fx268_changed_existing_context_uses_full_inventory_before_publication` (document.rs:19389).

Gaps found:

- After the suffix splices `add_paragraph` and `add_table` (document.rs:20778 to 20779), the block at 20782 runs only `fx297_assert_exact_body_key_producers(&borrowed.inner)`. That helper recomputes fresh producers from the Native document. It never compares the stored `borrowed.owners`, `indexes.body_paragraphs` or `indexes.body_tables` written by the splice path. Splices take their story from existing owners (document.rs:6602 to 6606) and place new owners in `plan.blocks`. That is exactly the producer the amendment says must hold the new policy "after ... local splice, detached insertion". The only literal stored-owner comparison follows the shading publication (document.rs:20771 to 20776).
- No case covers the cache-only-negative scenario (optional blocks cleared while state and serial are retained), partial or absent pieces, a same-byte part replacement inside a live document (`equal_new_source` at 20786 is a fresh reopen checked by fresh producers only), a source failure, or a detached insertion or local graft.
- Existing splice, batch and plain-piece controls still compare through `body_unfingerprinted_address` (document.rs:21106, 21196 to 21249, 21286). They therefore cannot detect a producer that stores a physical Body key under the new policy, and the new fx297 controls do not cover those producers' stored values.
- `fx268_changed_existing_context_uses_full_inventory_before_publication` compares `prepared.owners` against the same full producer (document.rs:19449 to 19456). Both sides change together, so it passes before and after the conversion and does not discriminate the key policy.

The REPORT lists these carriers as "still selected" but does not declare the missing cases unqualified. Per the microscope step 4 rule, a promised control row disappeared when a reduced example passed.

### D3, the Body-key predecessor RED sits in the mechanism half, so the separated commits cannot each pass
`crates/rdocx-py/src/document.rs:20677`

`fx297_body_lookup_keys_cover_real_full_piece_and_projection_producers` ends with `assert_eq!(full, piece, ...)` at document.rs:20677. Its actual predecessor run failed at exactly that assertion, with only the Body fingerprints differing (`/private/tmp/s961-f297-missing6-continuation-4/predecessor-1/case-4.stderr`, physical `14348371538285532386` versus `0`, with identical order and TableCell stories).

This test is present in `/private/tmp/s961-f297-production-implementation-1/mechanism-only/crates/rdocx-py/src/document.rs:20603`. `BODY_KEY_ONLY.patch` does not carry it, and the patch's last hunk uses the test's closing lines as context. Applying `BODY_KEY_ONLY.patch` to the mechanism-only binding file reproduces the worker file byte for byte, which confirms that partition. The mechanism commit would therefore carry a test that fails until the body-key commit lands. Because of that context dependency, the order cannot be reversed. The labelled behavior commit also lacks its own primary RED to GREEN discriminator. This conflicts with the plan's requirement that the key change land in its OWN labelled reviewed commit (plan lines 405 to 407) and with `/verify` before each commit. Moving this test, or at least its `full == piece` and projection equality assertions, into the body-key half would close it. The Native strict-rejection premise in the same test is policy-independent and can stay with either half.

## Smells

None.

## Nitpicks

- `crates/rdocx-py/src/document.rs:5373`, `location.clone()` (and `table.clone()` at 5376, 6290, 6293) allocates a fresh part String and path Vec for every non-Body address and then writes back an identical value. Moving the value out with `std::mem::replace` would avoid that, and it touches every full and piece inventory and every local cell publication.
- `crates/rdocx-py/src/document.rs:6283`, the 15-line conversion loop is duplicated verbatim from 5366. Because the match is exhaustive the compiler keeps both copies in step, but one private function in the same file would state the policy once.
- `crates/rdocx-py/src/document.rs:12285`, the boxed return for the seven declines after `pending_block` is set is not exercised by any property control. Gate 6 always declines at the first context check (unboxed return at 12280), so the cfg(test) row-buffer move assertion at table.rs:2108 is observed only on the unboxed branch.
- `crates/rdocx-py/src/table.rs:2125`, nothing pins the commit-first then `table_mut`-second order. The final unsavable memo state is private Native state, and for qualified sources both orders give identical bytes. The order is correct as written.

## Not found

Item 3, owned declined cell table:

- **correctness, all 24 false and error phases.** A whitespace-insensitive comparison of the new helper body with the HEAD `apply_local_cell_edit` body differs only in the two Option slots, the block take at the Arc point and rustfmt line wraps. All 24 `return Ok(false)` sites keep their original phase. Seventeen precede `pending_block` and return the unboxed candidate. Seven follow it (after-reader None, five-way fact mismatch, missing routes, incomplete routes, bucket leftover, `!retire && newborn != 0`, unknown parent family) and return `*table`. Error exits are unchanged: the after-reader Err, eight `try_reserve` Errs, `prepare_scopes`, the cfg(test) refusal and `commit_scopes`. No fallible step follows commit. On Err both slots drop and nothing replays. The `unreachable!` at 12283 holds because no `Ok(false)` follows the take at 12131.
- **contract.** The boolean wrapper maps None to true and drops Some before returning false. The Paragraph.text (document.rs:11740) and Cell.text (table.rs:2600) callers are unchanged. Only PyCell::edit consumes the table, and its five callers at table.rs:2736, 2752, 2781, 2808 and 2831 are the only PyCell::edit callers. Conversion and setter order are preserved, and the fallback closure is unchanged when `reuse` is false.
- **work contract from call sites.** Native candidate: one source-table clone, setter call 1 and resource validation (rdocx document.rs:40502 to 40545). Helper false: no clone, returns by move. Join: `content_index_of_table` reads `tables()` and scans direct content. This is the only new work and it is named in the contract. Then the old `clone_for_staging`. `commit_direct_body_table` asserts the proof, moves the table into the clone's existing Box, invalidates layout and sets the memo. `table_mut` re-invalidates, restoring the old uninitialized memo, then the cell lookup without the setter, then unchanged `adopt_property_edit`. No extra table clone was found. The cloned old table is dropped at commit, as in the old path, where the setter mutated it in place.
- **panics.** `commit_direct_body_table`'s `assert!` holds on the staging clone, because the debug and release `OpcPackage` clones copy part Arcs (oxml-opc package.rs:235 and the debug Clone at 250), and doc part name and namespace vectors are cloned too. The kind `panic!` is excluded because `content_index_of_table(table) == Some(slot)` is evaluated on the unchanged inner. Row and cell indexes were proven by the candidate.
- **carry/reset.** The reuse path ends in the same `adopt_property_edit`, so pending piece transfer, relocation and fallback are untouched. Gate 8 retains real add_tab and Table.style resets and dormant no-op positive controls.
- **tests, gate 6.** All five property subjects, held, neighbor and fresh text, serial, scopes, exact owner and projection rebuild, `saves_as`, bytes and reopen are asserted before the callback-count loop. The `calls == 1` assertion would fail on the old double-setter path. The Native Some plus false premise is asserted (`publication == [0, 1]`) and not seeded.
- **structure.** No new trait, generic, file or public API. The boolean adapter is the plan-selected compatibility shim.

Item 4, ordinary Body lookup key:

- **producer roster.** The conversion is applied after every physical join in `word_owner_addresses` (FormSources raw keys are captured earlier and are fingerprint-free through `form_source_key`, document.rs:5016) and in `word_piece_owner_addresses`, and to successful `paragraph_story_locations` values only. The `.ok()` error policy, cell_paragraphs and table_slots are untouched. Splice and placement producers take their story from existing owners (document.rs:6602 to 6606, 11872 to 11875). Converted values are idempotent under reconversion.
- **consumer and leak roster.** Internal lookup is fingerprint-insensitive through `route_hash` (4553), `same_story_owner` and `same_content_owner` (4936 to 4944), `same_route`, `PropertyOwnerKey` and `word_route_key`. Every Native entry reached from a stored key refreshes first: `ParagraphLocation::refreshed` (paragraph.rs:175), `TableLocation::refreshed` (table.rs:89), `current_*_owner` (document.rs:11067 to 11160), and the row, cell, split, merge, picture and replace paths at table.rs:1192, 1305, 1352, 2329 and 2438. `paragraph_route` and `indexed_*` results feed only capture, publication selection and numeric local routes. Public `PyStory` exposes kind, part and owner index only, never a fingerprint (document.rs:13087 to 13104). Insertion end selectors come from Native `ContentLocation::end` outside the converter. Standalone TableCell stories stay physical, and the stored Cell `story` is never converted.
- **Native unchanged.** The Native diff contains no StoryId, fingerprint, Eq or Hash change. The strict rejection negative at document.rs:20662 uses a nonzero physical fingerprint.
- **F-X286 comparator.** No comparator or `unfingerprinted_*` helper is modified by the diff. The literal 31/30 comparator described in `.claude/plans/F-X286-design.md` is not part of this worker.
- **output, error and lifetime.** The converter is infallible and takes ownership. No public XML, signature or result channel changed.

## Not completed

- Nothing was executed, compiled or formatted. All test reasoning is static. The D1 mismatch construction is a source trace, not an observed run.
- The literal F-X286 mandatory comparator source lives outside this worker. I confirmed that the diff does not touch it but did not audit its implementation.
- The complete 110-line inventory of owner-location reads was sampled by family against the candidate report's consumer table rather than line by line. The families checked are listed above. Lines 8300 to 10500 (prepare and install internals) were read only at the publication-selection and relocation points.
- Items 1, 2, 5 and 6 of pass 1's remaining work are outside this pass.
- Process disclosure: outside the authorized review file, this pass wrote temporary comparison copies under its session scratchpad, `/private/tmp/claude-501/-Users-atulsharma-Documents-projects-tensorbee-rdocx/1e0d6863-c852-4f61-8e77-35c4f2d65b1d/scratchpad/`. These were HEAD extracts of the binding files, helper excerpts, a diff listing and an `apply/` copy used to verify `BODY_KEY_ONLY.patch`. An attempt to delete them was refused by the permission system, so they remain. No worker, packet or canonical file was modified. The worker still shows the same 18 modified paths.
