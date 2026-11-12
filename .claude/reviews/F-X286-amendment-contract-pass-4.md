# F-X286 amendment, contract, pass 4

**Reviewed**: `/private/tmp/s961-f286-amendment-1/PLAN_AMENDMENT.md` revision 4,
SHA256 prefix `9de6abd1de22a7bf`, against revision 3 (`PLAN_AMENDMENT.v3.md`,
`8b9f06587d5bc1bf`) and pass 3 (`reviews/F-X286-amendment-contract-pass-3.md`).
This is a bounded affected pass: a full diff of v3 against v4, with each hunk
checked against the pass 3 findings and against section 4 of the amendment.

**Reviewer**: claude independent design reviewer

**Verdict**: Approvable. D9, S8 and S9 are closed. No new defects, smells or
nitpicks. Nothing outside the three findings changed, and nothing widened.

## Pass 3 findings

| ID | Status | Note |
|---|---|---|
| D9 | Closed | Check 4 now runs only when `K` is defined and C2 or C3 fails (`PLAN_AMENDMENT.md:317-322`). When `K` is undefined, check 1 reports the mismatch, no key is excluded, and check 2 compares every key raw, the main part and any key sharing its allocation included. The A286-11 (f) GREEN expects `package.main_part_key` and `package.parts.other`, `int04_applied` false and no `package.parts.main` (`:532`). That matches the check rules. The coverage summary (`:355-357`) and the uncovered list (`:404-405`, `:418`) were updated to match |
| S8 | Closed | A286-9 (c) now counts every place expression that mutates `published_context`: assignment, `as_mut`, `take`, `replace`, `get_or_insert` and every `&mut` borrow passed on. It also counts every struct literal or whole-value write of `PyDocument`. The expected set is the section 2 set-point table re-derived from the F-X298 roster, and the check runs on the final rebuilt overlay (`:530`). Section 9 repeats this as a rebuild item (`:597-598`) |
| S9 | Closed | A286-9 states that dropping the runtime `to_bytes` leg rests on a bounded search and names the 31790 then 28726 candidate path (`:530`). Section 9 adds a rebuild check for that path. If the path is reachable, a reviewed runtime leg is required before evidence (`:592-596`) |

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Verified facts

- **The diff touches only these regions:**
  - the revision header,
  - check 4 and its two follow-on sentences in section 4,
  - the uncovered-operations list,
  - the A286-9 and A286-11 rows,
  - two section 9 rebuild items,
  - the new section 13.

  Nothing in sections 2, 3 or 5, the reader classification table, C1 to C3, the key rule, or the INT-03 classifier changed.
- **No widening.** The new check 4 wording does not shrink what is compared raw:
  - **`K` undefined:** check 2 compares the main part raw, because check 1 excludes no key.
  - **`K` defined but unequal across sides:** C1 fails, check 1 excludes no key, and check 2 again covers the main part.
  - **`K` defined and equal, C2 or C3 failing:** check 4 compares it.

  INT-04 still exempts the raw main part only when C1 to C3 all hold.
- **Revision 4 adds no new source citations.** The ones it repeats (31790, 28726, 29568-29578, 29419) were verified in pass 3.

## Not completed

- No build or test was run.
- Whether the S9 candidate path is reachable is still unestablished. It is now an explicit rebuild item, not an approval condition.
