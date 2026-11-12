# F-X298, stage3-snapshot, pass 7

**Reviewed**: frozen snapshot `/private/tmp/s961-f298-stage3-snapshot-1`.
- WORKTREE_AT_SNAPSHOT.patch and STAGE3_WORKTREE.patch are both sha256 43dbc26c24d101c973795f9866ff7f858773d184653be9ee4f4b21f5e10aef53 against Base d6219d76 (36 files).
- STAGE2H_WORKTREE.patch is 7f441259, the pass 6 input. STAGE2H_TO_STAGE3.diff is edd76a1e.
- The plan copy is 3f18f4b2 (the canonical 1982fb4d text). The other files are progress 23d736e5, RUNS.json 939e6327, STAGE3_FINAL_SHA256 0e2a00ce, RED_SWAP_OLD.diff 6e8f6e0a and four MUTANT diffs. Every SNAPSHOT.sha256 entry matches.
- The stage 3 tree was rebuilt in the session scratchpad from Base plus the patch, for reading only. It matches every STAGE3_FINAL_SHA256 entry.
- The rebuilt tree differs from stage 2h in seven files: the plan, `crates/rdocx-py/src/document.rs` (783 diff lines), `crates/rdocx-py/tests/test_core.py`, and HLD 03, 04, 10 and 12.
- Line numbers are stage 3 tree lines. No cargo was run.

**Reviewer**: claude independent microscope subagent (same reviewer as passes 3 to 6)
**Verdict**: 0 defects, 0 smells, 2 nitpicks

## Prior findings status

| ID | Status |
|---|---|
| N11, plan divergence | Closed. The worker plan copy is the canonical text. It now holds both earlier INT engineering clarifications and "INT clarification 1" (`.claude/plans/F-X298-design.md:405`, `419`, `434`), so the HLD 03 citation resolves |
| All earlier IDs (D1 to D5, S1 to S9, N1 to N10) | Still closed |

## Contract checks (plan lines 329 to 403, A3, A4, C3, Child b)

**New pieces share the current slot.** In the stage 3 tree, `crates/rdocx-py/src/document.rs` no longer calls `BodyContent::clone`. Every newly built `WordBlockPiece` uses `Arc::clone` of the current slot:
- the unqualified prefix and suffix branches (5820, 5860)
- changed pieces (5846)
- the splice insert (5927)
- the local cell replacement (12375)

The qualified prefix and suffix branches still push `Arc::clone(piece)`, the whole old piece. Opened plain facts now supply only owners (5827). That matches "Genuinely newly constructed/inserted WordBlockPieces use the actual current body-slot Arc" and the retained whole-piece clause.

**Equal-new miss.**
- `Arc::ptr_eq` fails, so `aligned_block` (5732) runs the old `piece.block == slot` payload equality.
- `qualified_block` then runs its unchanged owner guards.
- On success the old piece is pushed unchanged, with no rebind. The repeat leg of `fx298_equal_new_slot_misses_pointer_and_keeps_old_piece` keeps missing. Run 340 prints `repeat=1 work=[6, 4, 12, 0, 0]`.

**`pure_primitive_block` (5658).** It admits only blocks that are equal to themselves, so pointer identity implies the old guard would pass. I found no accepted variant where the old guard could decline.
- **Old guard:** `aligned_block` is exactly derived `PartialEq` on `BodyContent`, `CT_P`, `CT_R` and `RunContent`. All four are `#[derive(PartialEq)]`.
- **Admitted values:**
  - `RawXml(Box<Vec<u8>>)`
  - a paragraph destructured without `..`: all ten `CT_P` fields, with `properties` None and nine empty vectors
  - runs destructured without `..`: all five `CT_R` fields, with `properties` None and three empty vectors
  - run content that is only `Text(CT_Text { String, bool })`, `Tab`, `Break(BreakType)`, `Symbol { String, u16 }` or `SpecialCharacter(_)`
- **Reflexivity:** `BreakType`, `SpecialCharacter` and its `ST_PTab*` fields are `Copy + Eq` enums. There is no float, cell, cache or `OnceLock` in the admitted set, so derived equality is reflexive on every admitted value.
- **Excluded:** every variant that could carry private or source state: Field, Drawing, DeletedText, the note and comment references, run properties and raw children, paragraph markers, controls, revisions, equations and rubies.
- **Remaining guards:** the owner and context guards of `qualified_block` still run after the pointer hit.
- **Aliased slots:** alignment is positional, so a slot that aliases another slot's allocation is compared only with its own piece. That gives the same outcome as the old equality.

**`WordOwnerIndexes::earliest` (4784).**
- It filters the route bucket by `same_route` and takes `.min()`, so it returns the minimum matching physical index whatever the bucket order is.
- `prepare_word_revision` (11486 onward) uses it for `selected_index`, falls back to the old linear `position` when no bucket member matches, and asserts in debug, under `guarded`, that the two answers are equal.
- Correctness relies on every owner being in its route bucket, the same premise `find` relies on. Bucket maintenance (`index_owners`, `index_owners_again` and the local update sites) is unchanged from Base. The only stage 3 additions touching `by_route` are `earliest` and tests.

**Local cell commit (12307 to 12378).**
- The prepared table is taken out of `pending_block` and moved into `commit_direct_body_table`. There is no clone, and the old `(**table).clone()` is gone.
- `word_owners_with_states` runs before the revision commit, as before.
- Only infallible index updates follow the commit:
  - `by_generation`
  - owners
  - route and parent buckets
  - cell routes
  - snapshot scope
  - the piece rebuilt from `body_children()[body_slot]`
- `commit_direct_body_table` (rdocx document.rs:42238) installs `Arc::new(BodyContent::Table(..))`, so the piece holds exactly the installed slot.

**Counting and A4.**
- `WORD_PIECE_POINTER_WORK` counts pointer hits and pure-guard nodes, debug-only and suppressed under `WORD_GUARDING`.
- The linear selection closure now counts visited owner records, which the old `position` did not.
- GREEN run 340 matches the A4 numbers in the progress file exactly:
  - size 8: text `[16, 14, 42, 1, 0]`, 37 visits, insert `[0, 0, 0, 0, 0]`, 177 visits
  - size 64: `[128, 126, 378, 1, 0]`, 261 and 1241 visits
- That is `[2N, 2N-2, 3(2N-2), 1, 0]`, with owner and index visits growing with the body. The plan's "no constant-time whole splice" holds.

**Controls and REDs.** The mutant and swap diffs are against `document.rs.green` (blob 4069bfa3, sha256 b59b498a). That is the binding source of runs 330 to 332, before rustfmt (333) and the `expect_err` clippy fix (335).
- I applied each kept diff to that file. The results hash exactly to the source each run recorded:
  - M1 35ba171a, run 323
  - M2 7ec99115, run 325
  - M3 and M4 1993fb6b, run 327
  - M5 aa8ea3bb, run 329
  - RED_SWAP_OLD d4c41fb2, run 321
- So each mutant differs from the GREEN source only by its diff.
- A whitespace-insensitive diff of the green file against the final file shows only formatting and the `err().expect` to `expect_err` change.
- The REDs discriminate:
  - Run 321 fails 8 of 8 new controls on the old code. For example, the new-piece control shows 5 model clones.
  - M1 fails the equal-new control.
  - M2 fails four controls, including A4 `[23, 21, 63, 1, 0]`.
  - M3 and M4 fail five controls: guard nodes 4 instead of 12, and the earliest member.
  - M5 fails four controls: guard nodes 0, and 14 unsupported pointer hits.
- Run 319 used an earlier swap against a different green blob (cd03fbe6). Run 321, rebuilt in run 320, is the authoritative RED.
- GREEN: runs 340 (9 of 9) and 341 (45 of 45). Run 339's artifact hash d9a66198 equals the current binary.

**A3 equivalence.** `fx298_owner_splice_matches_real_full_inventory` is a genuine full-inventory reference.
- After every step it calls `fx297_assert_stored_body_keys`, which compares the stored owners with the fresh producer `fx297_assert_exact_body_key_producers`. It also compares the index projections with `WordIndexProjections::of`.
- The controls that print a `work=` vector also call `fx298_assert_full_inventory` (21475) before checking any allocation.
- The aliased and independent runs produce equal step records, saved bytes and reopened text.

**Python expectation (1 to 0 clones).** This is acceptable pending the installed final gate. `WORD_PIECE_MODEL_CLONES` (5613) no longer has any incrementer, so `== 0` follows from source and cannot fail on its own. See N13. The test's other assertions are unchanged.

**HLD.**
- HLD 03 (piece ownership, pointer-first envelope, equal-new carry, earliest selection with fallback and debug comparison), HLD 04 (a held allocation is no source authority) and HLD 12 (the new controls) match the source.
- HLD 10's new paragraph at 4712 is accurate.
- See N12 for an older HLD 10 paragraph that the change made inconsistent.

**Suites.**
- Runs 335 and 339 to 347 carry sha256_before and sha256_after equal to STAGE3_FINAL_SHA256.
- Named rdocx set 33 of 33. rdocx-oxml 1313.
- rdocx-layout fails only issue424, which Base run 291 attributes to Base.
- Runs 345 to 347 fail exactly the 2, 7 and 8 tests that Base runs 170 to 172 fail.

## Ruling on open question 2

Plan line 368 ("Owner lookup across a collision bucket selects the MINIMUM matching current physical index ... preserving old earliest owner semantics") does not require changing `find` or its callers in this story. It should be read with:
- Child b: "Use existing indexed owner lookup instead of linear position only when its same_route/first-owner relation is proved"
- C3: "Earliest physical owner/parent semantics"

Read that way, the rule governs an owner lookup that F-X298 moves from the old linear earliest search onto the route bucket. Stage 3 moves exactly one, `selected_index` in `prepare_word_revision`, and applies the minimum there.

`find` (4769) and its callers are Base indexed lookups that F-X298 does not change. The bucket maintenance they read is also Base. Each caller is an owner lookup by route in the general sense, but none is a conversion from linear position:

| Caller | Line | Lookup |
|---|---|---|
| `indexed_paragraph_location` | 10636 | paragraph owner by route |
| `indexed_table_location` | 10677 | table owner by route |
| `indexed_cell_location` | 10720 | cell owner by route |
| `capture_owner` | 10950 | owner of a public handle |
| `capture_prepared_owner` | 10980 | owner in a prepared inventory |
| `prepare_plain_paragraph_xml` | 11268 | run owners by accepted run path |
| `try_local_cell_paragraph_text` | 11809 | paragraph owner |
| `apply_local_cell_edit_retaining` | 11933 | table owner |
| `apply_local_cell_edit_retaining` | 11965 | paragraph owner |

All nine agree with the minimum whenever routes are unique among live owners. `same_route` compares the physical location plus the run path, cell coordinates or hyperlink index, which makes routes unique. The only duplicate routes in this feature are synthetic, in the selection control. Converting `find` is not required. A debug assertion there would be optional hardening.

## Note on open question 5

The release-profile `while_let_loop` errors in run 337 are at the two `loop` blocks in `crates/rdocx-oxml/src/placeholder.rs`, now at 591 and 653. Both loop bodies are byte-identical to Base lines 569 to 600 and 631 to 650. The lint fires only when `#[cfg(debug_assertions)] literal_work_add(..)` compiles out. This is Base code. Stage 2d changed only the signature and return values of the enclosing `try_direct_literal`, not these loops.

## Defects

None.

## Smells

None.

## Nitpicks

- N12. The opened-paragraph model loan is now produced but not consumed, and two HLDs describe it differently.
  - `Document::opened_plain_body_paragraph_facts` (`crates/rdocx/src/document.rs:37646`) still builds the `Option<Arc<BodyContent>>` model loan per paragraph, through `offered_canonical_blocks`.
  - Its only production caller, `WordPieces::assemble` (`crates/rdocx-py/src/document.rs:5780` and `5830`), now ignores it.
  - `docs/hld/10-bindings-spec.md:4721` still says cold batches "optionally lend current immutable staged model Arcs", while HLD 03 now says the batch "lends no model".
  - One sentence reconciling the two, or dropping the unused loan, would remove the mismatch and the unused work.
- N13. `allphase.word_piece_model_clones` (`crates/rdocx-py/src/document.rs:5613`) has no incrementer left. The Python assertion and the A4 `insert_work[4] == 0` therefore cannot fail. Detection of a reintroduced piece copy rests on the pointer checks of `fx298_new_pieces_share_current_slots`, which is adequate, but the key now measures nothing.

## Not found

- **Correctness, panics, ooxml:** no new defect.
  - The `unreachable!` in the local commit follows the existing successful-publication invariant.
  - `body_children()[body_slot]` follows the install at the same slot.
- **Structure:**
  - No new trait, generic, module or file.
  - `pure_primitive_block` reduces the cases a reader must consider by exhaustive destructuring.
  - `earliest` mirrors `find` with one changed reducer.

## Not completed

- No cargo or pytest was run. The installed Python debug-extension run of `test_fx268_cold_pieces_share_current_immutable_models` remains a final gate item.
- The F-X286 memory and RSS accounting of the moved detach cost, noted in the progress open items, is out of scope.
