# F-X319, microscope, pass 1

**Reviewed**: the uncommitted working-tree diff of `work/f-x319-claude` (worker `rdocx-s961-f-x319-claude`, HEAD d1d597b7, the claim Base). Three files, 587 insertions and 9 deletions: `crates/rdocx/src/field.rs` (43 lines), `crates/rdocx/tests/integration_test.rs` (549 lines), `docs/hld/04-opc-and-packaging.md` (4 lines). `git -C <worker> diff | shasum -a 256` is bd3208c91c7a3e20100f048c1590d657ad8ac51abc6809f839a6c3aa6c2f8c6c, equal to the custody copy `F-X319.diff`.
**Contract**: `.claude/plans/F-X319-design.md`, status approved, revision 2 with the approval note.
**Reviewer**: independent microscope reviewer, not the writer.
**Verdict**: 0 defects, 0 smells, 3 nitpicks

## Method and own evidence

Every run used my own export `/private/tmp/s961-f319-mic1-export` (`git archive d1d597b7`) and my own target `/private/tmp/s961-f319-mic1-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, oracle bin first on PATH. Source states were switched in place in one tree, each with its sha256 recorded.

| Run | `field.rs` | Result |
|---|---|---|
| New test, Base plus test only | b38a6324 | exit 101. RED in A1A2 rich0, rich1, sections, A3 rich0, sections, A4 rich0, rich1, sections, and the fragment references of A5a and A5b. GREEN in A7 rich0 and sections. A5 held note and comment `Item` and every leg's body marks equal to expected. Matches the writer's `logs/base-new-test-legs.txt` leg by leg |
| F-X316 test `--nocapture`, Base | b38a6324 | 19 digest lines, byte-equal to the writer's `logs/base-f316-digests.txt` |
| New test and F-X316 test, fixed | 39efd021 | 2 passed. 19 digest lines equal to Base (A6) |
| Existing controls, fixed | 39efd021 | regression 66 passed, lib 16 passed, integration 13 passed with 1 ignored (the writer's 12 plus the new test) |
| `cargo fmt --all --check`, `cargo clippy -p rdocx --all-targets -- -D warnings` | 39efd021 | both exit 0 |
| `python3 scripts/hash_harness.py --check` | 39efd021 | 49 entries match |

## Correctness of the region branch

- `crates/rdocx/src/field.rs:5458-5462`. The shared sets are computed after `find_body_region_end` and `resolve_region_records`, so no region error changes order. The slice `items[index + 1..end]` is always template content, because every `expand_rich_body` caller passes the template body or a sub-slice of it (`field.rs:5171`, `:5218`, `:5466`). Serialising it cannot fail where the whole template did not.
- `crates/rdocx/src/field.rs:5478-5488`. The row remap is now kept and handed to `remap_rich_record_companions`. `BodyIdentityRemap.comment_ids` is never populated by `remap_fragment_xml_identities` (`field.rs:14559-14603`), and note ids are not remapped, so a row's template note and comment ids after the remap still equal the slice's ids. The shared exclusion therefore compares like with like.
- Nesting. The outer exclusion covers the inner slice, and each patch maps the names the content currently holds, so chained renames stay consistent. My mutants M6 (skip the outer patch when the slice holds a nested region) and M7 (skip the patch at depth two) are each RED only in A4, so A4 rejects a patch applied at one level only.
- Zero rows. `rich_shared_companions` runs and its result is unused. A7 GREEN on both trees.
- Repeated sibling regions. Probe P1, two `Items` regions in one body: every reference resolves on the fixed source and is dangling on Base, with equal body marks on both.
- Held entries inside a nested region. Probe P2, the A5 held paragraph moved inside `Items` nested in `Groups`, both modes: held note and comment stay `Item` on both trees, every fragment reference resolves on the fixed source, and body marks are equal on both.
- Plan Semver's unprobed benign case. Probe P3, a fragment footnote naming `Item`, which the fragment does not define, in a region that defines `Item`: Base leaves both rows' notes on `Item`, which no longer exists. The fix maps row 1's note to `MailMerge1` and row 2's to `MailMerge2`, each its own row's copy. Body marks are equal on both trees. The plan's claim holds.
- Held outside the region versus fragment-owned. A note or comment held outside the region is never reached from the row's content, because row content is the slice plus imports. Fragment-owned entries get fresh ids at import, so they cannot collide with the shared sets.
- Header and footer scope. `import_rich_fragment` (`field.rs:5555-5573`, the flag at `:5563`) passes `false` for final section properties, but a fragment whose body carries a mid-body section break still brings header and footer copies. `remap_rich_record_companions` patches only note and comment parts, so REF fields and anchors in such copies are not followed. That is F-X318's registered scope (`docs/hld/14-development-backlog.md:9430-9438`, and the plan's omitted axes at `.claude/plans/F-X319-design.md:229`), not a gap of this story.

## Mutant coverage

The writer's N1 to N4 diffs and logs in custody match the plan. I added four mutants on the fixed source, each applied in place and restored to 39efd021:

| Mutant | Change | Result |
|---|---|---|
| M5 (b6850221) | drop only the note exclusion, `&[], &shared_comments` | RED in A5a and A5b only. Held note `MailMerge2`, held comment `Item` |
| M6 (07c6395d) | skip the patch when the slice holds a nested `TableStart` | RED in A4 rich0, rich1 and sections only |
| M7 (59f16976) | skip the patch at region depth two and deeper | RED in A4 rich0, rich1 and sections only |
| M8 (b47100cc) | shared sets computed from the expanded row, not the template slice | RED in every A1 to A5 leg, A7 GREEN |

No surviving mutant was found. With M5 next to the writer's N4, each half of the shared exclusion is discriminated on its own.

## Defects

None.

## Smells

None.

## Nitpicks

- `docs/hld/04-opc-and-packaging.md:2186`, the inserted sentence leaves the ragged line `bookmarks. Section mode expands every top-level` instead of reflowing the paragraph. Rendering is unaffected.
- `crates/rdocx/tests/integration_test.rs:33274`, A5 pins the held exclusion at region depth one only. Probe P2 shows the nested case holds and the code path is the same at every depth, so this is a coverage note, not a gap the plan promised.
- `crates/rdocx/src/field.rs:7468-7469`, the helper's doc comment says "Every record and region row that copies the content shares them", but today its one caller is the region branch. The record half becomes true when F-X318 adds the section-mode caller. The text is the plan's own (`.claude/plans/F-X319-design.md:111-112`).

## Contract

The product change equals the plan's Approach code and doc comment verbatim (`field.rs:5460-5488`, `:7468-7500`). No public item, signature, type, trait, module or file is added. `#[allow(clippy::type_complexity)]` at `field.rs:7470` is justified by the plan and matches `:5147`. The HLD 04 sentence at `docs/hld/04-opc-and-packaging.md:2184-2186` is word for word the plan's HLD impact text and is placed after the cited "fresh document identities before insertion." sentence. HLD 10 and 14 are unchanged, as the plan states. The writer's two recorded deviations, the test's size and the A5 (b) marks that were predicted but not stated in the plan, are accurate and do not affect any A-ID.

## Tests

- Every A-ID that is promised a RED is RED on Base, and every control is GREEN on both trees, observed in my own runs. One `assert_eq!` over the leg vector (`integration_test.rs:33411`) compares body marks and per-reference ownership, so a fix that renumbered body bookmarks would also fail.
- `owned_companion_references` fails closed. An entry whose tag cannot be read is not reported, so the expected vector no longer matches.
- `other-row` cannot occur with this fixture, because each row's names are distinct. P1's repeated tags reuse fragment text, so its `own` check is weaker, but the dangling check is unaffected.

## Hash harness

Unchanged: 49 entries match on the fixed export. `crates/rdocx/examples/generate_all_samples.rs` contains no `mail_merge`, `import_fragment` or `render_template` call, so no sample reaches the changed branch.

## Not found

- correctness: nothing beyond the notes above.
- contract: nothing.
- panics: no new `unwrap`, `expect`, indexing or arithmetic on untrusted input in the product diff. The slice `items[index + 1..end]` repeats the existing bound used at `field.rs:5468`.
- ooxml: no serializer or child-order change. The patch edits only attribute and instruction values inside the selected note and comment spans, through the existing F-X316 path.
- tests: nothing beyond the second nitpick.
- structure: one private helper with the call site and F-X318's planned second caller, no wrapper that only forwards.

## Cleanup

My export and target were removed with `rm -r` after the runs. The probe and the mutants lived only in my export.

Verdict: 0D/0S, 3 nitpicks.
