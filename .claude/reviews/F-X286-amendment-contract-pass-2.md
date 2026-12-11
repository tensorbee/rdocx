# F-X286 amendment, contract, pass 2

**Reviewed**: `/private/tmp/s961-f286-amendment-1/PLAN_AMENDMENT.md` revision 2,
SHA256 prefix `fb894f2e059265cf`, against revision 1 (`PLAN_AMENDMENT.v1.md`,
`deb89978`), pass 1 (`reviews/F-X286-amendment-contract-pass-1.md`), base plan
`.claude/plans/F-X286-design.md` `f40836f2`, current source at HEAD 90905bb6,
held `PRIVATE.patch` `3acda926`, diagnostic `EXPORT_FULL.diff` `5468fd3c`,
`owned_controller.py` `3ce19089` and `.claude/plans/F-X298-design.md`.

**Reviewer**: claude independent design reviewer

**Verdict**: Changes required, much narrower than pass 1. Of the 15 pass 1
findings, 14 are closed and D3 is partly open. Three new defects remain, all
in acceptance:

- the A286-13 binding leg never produces a superseded main part,
- no row exercises C1 or C3 failing,
- the precondition-or-withdraw rule silently shrinks acceptance.

C1 to C3 bound INT-04 soundly. They fail closed, and source largely backs
them. The reader classification held up under spot checks, with one missing
row (S5). Q-AMD-1 is answered below. A failing C2 is not hidden in any case.

## Pass 1 findings

| ID | Status | Note |
|---|---|---|
| D1 | Closed | The reader families are classified and INT-04 is narrowed to per-pair checks C1 to C3. The spot checks held, see Verified facts. One missing row is S5. The A286-13 problems are new findings D7 and D8 |
| D2 | Closed | The counter is compared only on the candidate legs of `ordinary`, `direct-fact-change` and `changed-context` (`PLAN_AMENDMENT.md:494-503`). Normal's values there match the companion (`EXPORT_FULL.diff` 975-989) |
| D3 | Partly open | A286-8 is closed by the leg (b) fault toggle, subject to S6. A286-9 leg (b) is sound. A286-9 leg (c) is probably vacuous as designed, see D8 |
| D4 | Closed | Section 1 now covers lines 221, 315, 526-527 and 623-626, checks 604 and 611, gives a proposed F-X298 note, and names the F-X298 worker (`PLAN_AMENDMENT.md:56-98`, `:597-601`) |
| D5 | Closed | The key `K` is recovered by pointer, is undefined when ambiguous, must be equal on both sides and is never wider than one key (`PLAN_AMENDMENT.md:289-313`). Nitpick N7 applies |
| S1 | Closed | `n_measured` is added, and the blind spot is stated with its INT-03 basis |
| S2 | Closed | Normal's check runs inside `guarded` with cached `piece.owners` |
| S3 | Closed | The record shape carries both `construction_site` and `native_entry`. The LocalCell binding run uses the real helper `memory_binding_pieces_omitted` (`PRIVATE.patch` line 352) |
| S4 | Closed | A286-11 (c) adds a non-main duplicate-key difference with equal save outcomes |
| N1 to N6 | Closed | All addressed as stated |

## Answer to Q-AMD-1

Short answer: no Cell API producer was found, and the answer does not affect
soundness.

**Only Cell.text can change the main part.**
- The cell property checked path is a clone, an optional
  `commit_direct_body_table` on that clone, then `adopt_property_edit`
  (`crates/rdocx-py/src/table.rs:2120-2148`).
- The cell Paragraph.text checked path is a clone, an edit, then
  `install_inner` (`crates/rdocx-py/src/paragraph.rs:981-990`).
- Neither path flushes. Both leave the raw main part byte-identical to the
  pre-edit part, so they cannot fail C2 and cannot create an INT-04 split.
- Only Cell.text reaches Native `try_set_cell_text`, which reopens
  (`crates/rdocx/src/document.rs:41434-41443`).

**The flush output is owner-free in every case found.** Owner-free means two
things.
- No root or body serializer shadow (`unsafe_serializer_namespace_prefix`,
  3257-3281).
- No non-redundant declaration on a modeled owner, meaning `p`, `tbl`, `tc`,
  `sdt`, `hyperlink` or `r` (`modeled_owner_name` 3392-3401,
  `rebinding_namespace_declarations` 2912-2922).

Every writer namespace emission I found in `crates/rdocx-oxml` sits on a
non-owner element:
- `borders.rs:100`, a generated `w:border` fragment,
- `run_properties.rs:2314`, `w14:textFill` inside `rPr`, reached only by a run
  property setter,
- `paragraph_properties.rs:649-660`, the preserved `numPr` root,
- `header_footer.rs:56-59`,
- part roots.

So no Cell API producer of a non-owner-free R_flush was found. This is a
bounded search, not a proof.

**Why it does not matter for soundness.**
- C2 is checked per pair, so a failure falls back to exact comparison
  (fail-closed).
- On the reopen route, a C2 failure is visible anyway. Reopen sets
  `plain_local_edit_blocked` from the same `plain_local_edit_facts` predicate
  (28726 and 29060-29065). The Native story-source route does the same at
  17640-17650. The direct side keeps `false`, and `plain_local_edit_blocked`
  is already a compared mandatory field. Such a pair fails with or without
  INT-04.
- So Q-AMD-1 affects qualification yield only. The default in section 8,
  recording the failure, needs no INT decision before evidence exists.

## Defects

### D6. No acceptance leg makes C1 or C3 fail

A286-11 (d) (`PLAN_AMENDMENT.md:510`) is a negative leg for C2 only. No row
builds a self-targeting relationship to show `int04_applied` false. No row
builds an ambiguous or differing `K`, for example two keys sharing one
allocation, to show `package.main_part_key` reported. The (c) rows that C3
guards are among the most damaging in the table: `remove_section` can reparse
R_open, and `image_data`, render and HTML can expose stale bytes
(`PLAN_AMENDMENT.md:379`). An implementation that skips C3 or check 1 passes
every listed row.

Fix: add two Native legs at the A286-11 location. One adds a part
relationship whose target resolves to the main part and expects
`int04_applied` false with `package.parts.main` reported. The other makes the
selected key ambiguous or unequal and expects `package.main_part_key`.

### D7. The A286-13 binding leg never creates a superseded main part, and its rejection claim is misattributed

The binding leg uses the `cache-only-negative` candidate leg
(`PLAN_AMENDMENT.md:512`). That leg's edit is `cell.setattr("shading", ...)`
(`EXPORT_FULL.diff` around 1001). Normal's checked path for a cell property
does not flush (`crates/rdocx-py/src/table.rs:2120-2148`), so both policies
keep the opened main part. Then `raw_main_part_equal` is true and INT-04 never
applies. GREEN's "`int04_applied` true" is then either unreachable or meaning
nothing.

The leg that does split is Cell.text on a cache-declined Normal against direct
BindingPieces, as in investigation row `item2_cell_text_main_part_forms`
(864 against 878). It should assert `raw_main_part_equal` false as its
precondition.

The Native leg is sound. Its LocalCell-side reference uses
`edit_story_paragraph`, which installs part bytes (`EXPORT_FULL.diff`
7893-7915).

Separately, the "Wrong implementation rejected" column names "Stretching
INT-04 over a reader in section 4's (c) rows". Every A286-13 fixture satisfies
C2 and C3, so an implementation that skips those tests behaves identically
here. What A286-13 actually discriminates is a misclassified reader, a (c)
reader filed as (a) or (b), among the readers it exercises. Restate the column
and rely on D6 for the stretching case.

### D8. Precondition-or-withdraw silently shrinks acceptance, and A286-9 (c) probably withdraws

`PLAN_AMENDMENT.md:490-492` lets a failed precondition make a leg vacuous and
withdraw its rejection claim in the receipt. `.claude/commands/design.md:112-115`
says a scope reduction needs an explicit decision. An automatic withdrawal
leaves the named wrong implementation unguarded while the row still reads as
passed.

A286-9 (c) shows the risk. It opens `p1-table-context.docx`, activates
authority, then calls `to_bytes` without any prior edit. Native `to_bytes`
replaces `*self`, and so changes context, only when `prepare_staged_output`
reports `normalized` (`crates/rdocx/src/document.rs:29568-29578`). Nothing
shows an unmodified opened document takes that branch. The likely outcome is
a vacuous leg and an unguarded "write at `to_bytes`" hazard.

Fix: a failed precondition fails the row until a reviewed replacement leg
exists. Decide the A286-9 (b) precondition from source now. It is decidable:
`root[2]` is the ordered root declaration vector, and
`read_facts_compatible` accepts any permutation (1921-1933). Redesign (c) to
publish a binding edit first, so `install_inner` sets `published_context`, and
then call a `to_bytes` that is shown to take the normalized branch, before the
cell edit.

## Smells

### S5. The reader table misses `opened_plain_body_paragraph_facts`

D1's disposition says all ten `kept_main_part` callers are covered
(`PLAN_AMENDMENT.md:607`). Caller 37180, in `opened_plain_body_paragraph_facts`
(`crates/rdocx/src/document.rs:37169-37236`), is not in the table. The binding
calls it from `WordPieces::assemble` (`crates/rdocx-py/src/document.rs:5662`).

On a superseded main part, `kept_main_part` passes. The edited table slot then
fails "every opening item must match", so Normal's binding takes the full
inventory where a reopened checked side takes the opened batch. This is a
class (b) branch and work difference, so nothing is hidden, but the row
belongs in the table.

Caller 37362 is `#[cfg(test)]` (37349), so the product count is nine, not ten.

### S6. The A286-8 (b) fault toggle must be scoped to the `after` call site

The approach is acceptable. It is overlay-only and `cfg(test)`. There is
canonical precedent in `FX283_REFUSE_LOCAL_COMMIT`, defined at document.rs 9
and used at 12212. The amendment also states that a natural `Err` is
undecided.

The risk is scope. `word_block_owners` is also the plan line 259 fresh
`before` read under omission, and it runs inside `assemble`. If the toggle
hooks the function rather than the call at 11895, BindingPieces declines at
the fresh-`before` `.ok().flatten()`. The leg would then pass for the wrong
reason. The receipt should show that the toggle was armed but unconsumed in
GREEN for both policies, and consumed in the late-placement mutant.

### S7. C2's "the superseded side always meets it" is too strong

`PLAN_AMENDMENT.md:327-329` grounds this in direct commits. A main part is
also superseded by binding installs of unflushed clones in every mode: table
style at `table.rs:788`, cell Paragraph.text at `paragraph.rs:981-990`, and
property adopt at `table.rs:2120-2148`. The opened bytes there need not be
owner-free. The text at 323 tests "each side", which is right. Drop the
"always" claim so no implementation tests only the checked side.

## Nitpicks

- N7. `PLAN_AMENDMENT.md:292-293`. `deterministic_part_key` is a
  module-private `fn` (`crates/oxml-opc/src/package.rs:2055`), not
  `pub(crate)`. The pointer-recovery conclusion is unaffected.
- N8. `PLAN_AMENDMENT.md:71-72`. The Related exclusion is at
  `crates/rdocx-py/src/paragraph.rs:976`. Line 981 is the clone that follows
  it.
- N9. State the `plain_local_edit_blocked` fact from the Q-AMD-1 answer in
  section 4. It shows that C2 on a reopened or story-source-installed checked
  side is already backed by a compared mandatory field. It does not hold after
  a flush-only path, where 31790 uses a different predicate.

## Verified facts

- C1 to C3 bound the (c) rows I checked to equal outcomes.
  - Under C2, the filtered-root shadow check at `set_story_source_xml_in`
    (17563-17574) gives `None` on both sides. Its root list is a subset of the
    full list, and with the full list C2 already returns `None` for every
    declaration (3266-3280).
  - Comment anchoring (33643-33740) only gets an owner list from the raw part,
    and that list is empty on both sides under C2.
  - Direct-cell eligibility on a reopened checked side is
    `!plain_local_edit_blocked` from the same predicate (29060-29065).
  - The unsavable diagnosis on the direct side is cached `None` at commit
    (41732).
- Class (a) spot checks held:
  - `paragraph_visibility` flushes a clone first (39537-39541).
  - `story_revisions` stages first (40912-40925).
  - `accepted_form_regions` is reached only through `read_form_state`, whose
    callers flush or stage first (`content_control.rs` 4052, 4064, 4075 and
    5779).
- The cited proof lines match: 4811-4813, 27172, 30136-30141, 31596-31602,
  `note_staging_work` 9088-9096 and `without_staging_work` 9262-9265. The
  existing comparator compares `plain_local_edit_blocked` and the root and
  body namespace fields, and does not compare the opening record or
  `LocalCellSource`.
- `deterministic_part_key` takes the minimum key with matching identity
  (package.rs 2055-2068). `resolve_rel_target` is at 1302.
- `memory_binding_pieces_omitted` exists in the held patch. `FX283` toggle
  precedent: document.rs 9, used at 12212. Plan lines 526-527, 604, 611, 315
  and 623-626 match the quotes in section 1.

## Not completed

- No build or test was run.
- Of the roughly 170 reader sites, I spot-checked about 15 sites and families,
  not all of them.
- Q-AMD-1 rests on a bounded search of `rdocx-oxml` writer namespace
  emissions and the owner predicate. It is not a proof that no Cell API input
  produces an owner, and the answer is fail-closed either way.
- Whether `to_bytes` normalizes an unmodified opened `p1-table-context.docx`
  was not established, so D8's statement about leg (c) is a probable outcome,
  not a demonstrated one.
