# F-X286 amendment, contract, pass 3

**Reviewed**: `/private/tmp/s961-f286-amendment-1/PLAN_AMENDMENT.md` revision 3,
SHA256 prefix `8b9f06587d5bc1bf`, against revision 2 (`PLAN_AMENDMENT.v2.md`,
`fb894f2e`), pass 2 (`reviews/F-X286-amendment-contract-pass-2.md`), current
source at HEAD 90905bb6, diagnostic `EXPORT_FULL.diff` `5468fd3c` and the held
`PRIVATE.patch` `3acda926`.

**Reviewer**: claude independent design reviewer

**Verdict**: Approvable after one small correction. Every pass 2 finding is
closed. One new defect remains: the GREEN expectation of A286-11 (f)
contradicts the section 4 check rules. Two smells and no nitpicks.

The four questions put to this pass:

- **Dropping A286-9 leg (c).** The stated source reason is accurate. The
  structural check replaces the leg adequately for the named wrong
  implementation once S8 is applied.
- **The (b) permutation precondition.** It holds at the cited lines.
- **Legs (e) and (f).** Both inputs really trip C3 and C1.
- **Widening.** No reclassification has widened.

## Pass 2 findings

| ID | Status | Note |
|---|---|---|
| D3 | Closed | A286-8 (b) is scoped as S6 asked. A286-9 (b) is decided from source, see Verified facts. Leg (c) is replaced by a structural check, see S8 and S9 |
| D6 | Closed, with D9 | (e) trips C3 and (f) trips C1. The (f) GREEN expectation is inconsistent, see D9 |
| D7 | Closed | The new `cache-only-negative-cell-text` leg reaches Native `try_set_cell_text` on Normal and the direct publisher on BindingPieces, and asserts `raw_main_part_equal` false first. The rejection column now claims only reader misclassification |
| D8 | Closed | A failed precondition now fails the row (`PLAN_AMENDMENT.md:503-505`) |
| S5 | Closed | The `opened_plain_body_paragraph_facts` row is added as class (b), and nine product callers are counted |
| S6 | Closed | The toggle is consumed only by the call expression at 11895 through `replace(false)`, and the receipt records armed and consumed state |
| S7 | Closed | C2 now says both sides are tested, names the unflushed-clone installs, and states where the `plain_local_edit_blocked` backing does not hold |
| N7, N8, N9 | Closed | As dispositioned in section 12 |

## Defects

### D9. The A286-11 (f) GREEN expectation contradicts the section 4 check rules

In leg (f), `/word/alias.xml` shares the main part's `Arc`, so `K` is
undefined on both sides (`PLAN_AMENDMENT.md:299-300`). Check 1 then reports a
mismatch, "and no key is excluded on that pair" (`:304-306`). Check 2 therefore
compares every key raw, including the main key and the alias, which carry
864-byte and 878-byte content on the two sides. Those differences are reported
as `package.parts.other`.

Check 4 is defined as "the raw bytes at `K`" (`:315-316`), and no `K` exists
here. Yet the (f) GREEN (`:523`) expects `package.parts.main`, not
`package.parts.other`. Under the new rule that a failed row stays failed, a
faithful implementation of section 4 would fail (f).

Fix either side, not both:

- Set the (f) GREEN to `package.main_part_key` and `package.parts.other`, with
  `int04_applied` false.
- Or define check 4 for an undefined `K`, for example comparing the bytes
  returned by `get_part(&doc_part_name)` on each side, and keep the current
  GREEN.

## Smells

### S8. Pin the predicate and the count of the structural check in A286-9 (c)

The check is a sound substitute for the wrong implementation it names, a
binding write to `published_context` at `to_bytes`, a splice or another
in-place mutation. That hazard is a code change, and a code inspection rejects
it deterministically.

As written, "assigned at exactly three sites" leaves two gaps.

- **Which writes count.** A grep for `published_context =` would miss writes
  through `as_mut`, `take`, `replace`, `get_or_insert`, a `&mut` borrow passed
  elsewhere, or a whole `PyDocument` replacement. The check should count every
  place expression that mutates the field, and every struct literal or
  whole-value write of `PyDocument`.
- **The fixed number three.** Section 9 says the set-point table is re-derived
  from the F-X298 splice roster when the overlay is rebuilt. That may
  legitimately add a whole-candidate install outside `install_inner`. Tie the
  expected count to the re-derived table. Run the check on the final rebuilt
  overlay, not on the held patch.

### S9. The source reason for dropping leg (c) is a bounded search

The cited mechanism is correct. Native `to_bytes` replaces `*self` only when
`prepare_current_field_models` reports a change (`crates/rdocx/src/document.rs:29742`,
then `29838`, then `29568-29578`).

"No input ... was found" is still a bounded result. One candidate path is the
predicate split that section 4 itself records under N9.

1. A flush-only publication sets `plain_local_edit_blocked` from
   `typed_document_is_unchanged && unsafe_prefix.is_some()` (31790). That gives
   `false` for an edited document with compatible nested owners.
2. A normalized reopen in `to_bytes` recomputes the field from
   `plain_local_edit_facts` (28726, 29060-29065). That gives `true` when owners
   remain.

A document with a compatible nested owner and a Field that needs normalization
might then change this context component in place across `to_bytes`, after an
install of a flushed candidate.

I did not establish that this path is reachable. The structural check guards
the named hazard either way, so this is not blocking. Say in A286-9 that the
reason is bounded, as section 8 does for Q-AMD-1.

## Nitpicks

None.

## Verified facts

- **A286-9 (b) precondition.**
  - `known_ns` skips `xmlns:w`, `xmlns:r`, `xmlns:mc` and `xmlns` from
    `extra_namespaces` (`crates/rdocx-oxml/src/document.rs:14156-14183`).
  - `p1-table.docx` declares `w`, `r`, `mc` and `wp` on its root. Swapping the
    first two leaves `root[0]` as the single `wp` entry, `root[1]` empty and
    `root[3]` empty.
  - `root[2]` is the ordered root declaration list (Native 2851).
  - `root[4]` is the body scope, built in declaration order (3249-3252), so it
    permutes as well.
  - `read_facts_compatible` accepts permutations of `root[2]` and `root[4]`
    with unique `xmlns` names (1921-1933).
  - `unsafe_serializer_namespace_prefix` is a `find_map` that returns the same
    answer in either order (3266-3280), so `plain_local_edit_blocked` does not
    change.
  - The contexts are unequal but compatible. Normal and exact G2 decline, and
    a compatible G2 commits. The leg discriminates.
- **(e) trips C3.** `resolve_rel_target("/word/document.xml", "document.xml")`
  resolves to the main part (`crates/oxml-opc/src/package.rs:1302` onward). Its
  `get_part_shared` pointer is `S`.
- **(f) trips C1.** `deterministic_part_key` filters by part identity
  (`package.rs:2055-2068`), so `/word/alias.xml` does not change `S`. Two keys
  then share `S`, so `K` is undefined.
- **No widening.** Between revisions 2 and 3, sections 2 to 5 change only in
  the following ways:
  - C2 wording, now testing both sides, which narrows.
  - One added class (b) reader row, which exempts nothing.
  - The Q-AMD-1 text, which matches the pass 2 answer and keeps its caveat.
  
  The INT-03 site list, the classifier, the coverage conditions and the key
  rule are unchanged. A286-9 (c) moved from a runtime leg to a structural
  check without dropping its named hazard.
- **D7.** The cell property checked path does not flush
  (`crates/rdocx-py/src/table.rs:2120-2148`). The Cell.text checked path
  reaches `try_set_cell_text` (2625), which reopens (Native 41434-41443).

## Not completed

- No build or test was run.
- Whether the S9 candidate path is reachable was not established.
- The remaining roughly 170 reader rows were not rechecked beyond the pass 2
  spot checks and the one row added in revision 3.
