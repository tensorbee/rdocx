# F-X318 design contract review, pass 2

Independent review of `F-X318-design.md` revision 3, sha256 f8e0e948f0ba13a2bb840e22fb2236319b1bc8f8d8bacc129e8d7d526b761258, against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass", and against pass 1 (`F-X318-design-contract-pass-1.md`). The reviewer is not the author. Every `plan:N` below is a revision 3 line. Other paths are relative to the canonical root unless they start with `DESIGN/`, the custody directory, or `WORKER/`, the F-X319 worktree `../rdocx-s961-f-x319-claude`.

## Verdict

Not closed. One Defect, one Smell, six Nitpicks. Pass 1's D2 and every pass 1 Smell and Nitpick are closed except part of S6. Pass 1's D1 is closed as stated, for chains of any length, first-page headers, headers shared between sections and repeated imports, but the second pass that closes it applies the joined map to text the first pass already renamed. When a fresh `MailMerge` name equals one of the fragment's original names, a header or footer REF is renamed twice and resolves to a different bookmark. Revision 2.1 got that input right. I reproduced it on the revision 3 prototype and on M14.

## Pin and source verification

- Canonical `sprint/s96.1` HEAD is e1118639. `git diff --stat d1d597b7 e1118639` touches only `docs/sprints/CURRENT_SPRINT.md` (+8, the F-X307 pin and test hygiene findings), so the d1d597b7 pin holds. A `git archive e1118639` export gives `field.rs` b38a6324 and `document.rs` 0bba2cd6, as plan:41 says.
- Every `document.rs` anchor in plan:89, :107, :252, :267, :402, :405, :406, :409, :428 and :527 reads as cited at HEAD: `reject_new_repeated_bookmark_ids` `:6310-6324`, `reserve_bookmark_id` `:6340-6344`, `canonicalize_bookmark_ids` `:27423-27514` with `occupied` at `:27439`, the drawing loop `:28593-28598`, `import_fragment` `:40202-40252` with its call at `:40224`, `insert_document` `:51278`, `append_document_content` `:51352-51363`, template calls `:53209` and `:53240`, `for_native_insert_document` `:1451-1455`, `import_content_staged` `:1575-1597`. Test placement holds: `rich_section_merge_keeps_each_record_part_and_identity` at `integration_test.rs:31171`, `fn form_tag` at `:32865`.
- Tracker status: `docs/sprints/BACKLOG.md:900` F-X318 `pending`, `:901` F-X319 `in-progress`. `.claude/plans/F-X319-design.md` is `approved`. Matches plan:424.
- Prototype identity. Applying `DESIGN/proto/field.f318r3.rs` and `DESIGN/proto/f318r3-document.diff` to the e1118639 export gives `field.rs` 77184ab4 and `document.rs` 52a34bd2, equal to `DESIGN/logs/rev3-proto-run1.sha.txt`. Applying the M14 edit gives b64a9f08, equal to plan:503 and `rev3-mutant-M14-no-second-pass.sha.txt`. `f318r3-on-f318r21.diff` adds only the second pass.
- Logs. `rev3-base-run1.log`, `rev3-proto-run1.log` and `rev3-mutant-M14-no-second-pass.log` hold the X1, X2, C3 and T1 lines that A13 (g), A14, the T1 consumer row and M14 quote, and they match. `rev3-fixed-existing-*.log` give 66, 12 with 1 ignored, and 16, as plan:504 says.
- F-X319 composition. `WORKER/crates/rdocx/src/field.rs` differs from `DESIGN/proto/field.f319.rs` only in the `remap_rich_record_companions` doc comment, so the F-X318 prototypes compose with the actual F-X319 code. F-X319's test is `rich_region_row_companions_follow_renamed_bookmarks`, placed directly after `rich_section_merge_keeps_each_record_part_and_identity`, which plan:432 expects. The 21 `PROBE O` and `PROBE R` lines are byte-identical in `f319-alone-run3.log`, `rev21-proto-run1.log` and `rev3-proto-run1.log`.

## Runs made for this pass

One `git archive e1118639` export at `/private/tmp/s961-f318-cp2-export` with its own target `/private/tmp/s961-f318-cp2-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. The custody probe was copied in as an extra integration binary with three added legs, run on the revision 3 prototype (`field.rs` 77184ab4) and on M14 (b64a9f08), `document.rs` 52a34bd2 in both. Both paths were removed with `rm -r` afterwards.

- K1, decoy. `story_fragment(tag, "Target")` with a second body paragraph `<w:bookmarkStart w:id="3" w:name="MailMerge1"/>`, text `decoy-{tag}`, `<w:bookmarkEnd w:id="3"/>` placed after the `Target` paragraph. Both rich methods over the template `Body` field with records `a`, `b`, `c`, and `import_twice` under both policies.
- K2, chain. A `Document::new()` with `set_header`, `set_first_page_header`, `set_different_first_page(true)` and `set_footer`. The default header defines `HdrMark` and references `FirstMark`, the first-page header defines `FirstMark` and references `FtrMark`, the footer defines `FtrMark` and references `HdrMark`. Mid-body section break as in `story_fragment`. Both rich methods, `cross_report`.
- K3, shared header. `header_bookmark_fragment` with its mid-body section paragraph repeated, so two sections reference one header part. Both rich methods and `import_twice` under both policies, `identity_report`.

| Leg | Revision 3 prototype | M14, the revision 2.1 behaviour |
|---|---|---|
| K1 rich, each output | header `ref` and footer `cref` `MailMerge2`, `REF MailMerge2 \h => Resolved("decoy-a")` twice | `REF MailMerge1 \h => Resolved("target-a")` twice |
| K1 sections | section 0 `Resolved("decoy-a")`, sections 2 and 4 `target-b`, `target-c` | `target-a`, `target-b`, `target-c` |
| K1 import, both policies | first copy `REF MailMerge2 \h => Resolved("decoy-red")`, second copy `target-green` | `target-red`, `target-green` |
| K2 rich and sections | every reference `own`, evaluations `FirstMark-c`, `FtrMark-c`, `HdrMark-c` per record | header `FirstMark dangling`, first-page header `FtrMark dangling`, two of three REFs `KeepStored` |
| K3 rich, sections, import | ids and names distinct, every body REF `own-header`, every REF resolves | not run |

## Pass 1 findings

| Finding | Status | Evidence |
|---|---|---|
| D1 | Closed as written. The cross-part case resolves in both orders (X1, X2), for a three-part chain through a first-page header (K2), for one header shared by two sections (K3) and for repeated imports (K3 import). The mechanism opens a new defect, D1 below | plan:192-201, :269, :464, :483, :503 |
| D2 | Closed. Re-pinned, statuses and the approved F-X319 plan cited, test placement in the re-pin list. One stale anchor left, N1 | plan:41, :424-428, :432 |
| S1 | Closed | plan:385, :481 |
| S2 | Closed. P10c shows sections 1 and 2 `Target other` | plan:457, :512 |
| S3 | Closed, with N4 on the wording | plan:403-405 |
| S4 | Closed, with N3 on the opening sentence | plan:432-446 |
| S5 | Closed | plan:377, :393 |
| S6 | Partly closed. The HLD 10 sentence now carries the note and comment rule, and the backlog text and title are proposed. The approval items are not yet well formed, S1 below | plan:22, :514-515 |
| S7 | Closed | plan:504 |
| N1 to N8 | Closed | plan:48, :503, :356, :481-482, :89, :463 (g), :504, :100 |

## Defects

**D1. The second pass renames a reference twice when a fresh name equals one of the fragment's original names, so a header or footer REF resolves to a different bookmark.** plan:192-201, :269, :512.

`BodyIdentityState::from_documents` fills `used_names` from the destination documents only (`crates/rdocx/src/field.rs:14412-14457`, called per import at `:5577`), and `allocate_name` skips only `used_names` (`:14476-14486`). A fragment's own bookmark names are therefore not reserved, and a fresh `MailMerge` name can equal an original name the fragment holds. The body remap applies its map once per attribute (`:14570-14575`, then `patch_body_identity_attributes`), so it stays correct. Rule 1 applies the importer's map to each copied part in the first pass (`freshen_copied_story`) and then the joined map again in the second pass. A reference the first pass renamed to `MailMergeN` is renamed again when `MailMergeN` is also a key, that is an original name in the fragment.

K1 shows it. `Target` takes `MailMerge1` and the fragment's own `MailMerge1` takes `MailMerge2`. The header REF to `Target` becomes `MailMerge1` in the first pass and `MailMerge2` in the second, and it resolves to `decoy-a`. M14 gives `target-a`. By the same reading, not run, it also happens when a copied part itself defines an original `MailMergeN` while it references a body bookmark that took that name. rdocx writes `MailMergeN` names into the bookmarks of its merge outputs, so a merged document reused as a fragment value or as an `import_fragment` source meets this. The outcome is worse than the predecessor's dangling reference, because the field update applies the wrong text with no diagnostic.

plan:269 says each part's fresh names "are not keys of the joined map" and that a `MailMerge`-form original "could collide with a fresh name, as in the body remap". The first claim is false for K1. The second is false because the body remap applies its map once. The HLD 04 sentence at plan:512, "its REF fields and anchors name the fragment's renamed bookmarks", is false for K1. No A-ID uses a fragment name of the `MailMergeN` form, so the test contract cannot catch it.

Repair: patch each copied part exactly once. For example, allocate every copied part's identity map first through `remap_fragment_xml_identities` on its uniquified wrapper, join their defined names into the importer's map, and only then patch each part with its own map joined under the full importer map. That gives the cross-part result of the second pass with no second application. Add a leg with the K1 fixture, header and footer references plus `import_fragment`, expecting `target-{tag}`. Add a mutant that restores revision 3's patch-twice step, which K1 rejects. Keep M14, renamed to "patch each part before every definition is joined", which X1 and X2 still reject. Correct plan:269.

## Smells

**S1. The three INT approval items are not yet well formed.** plan:22, :514, :515, :536, :1.

- Who applies the HLD 10 sentence. plan:22 says "Backlog text, title and HLD 10 updates proposed for the INT to apply at approval". plan:514 lists the HLD 10 sentence as an ordinary story edit, and the checklist at plan:536 makes it the implementer's. If the INT applies it at approval, the spec describes behaviour the code lacks, and `/complete-feature` applies it a second time. State one owner. HLD 10 belongs to the story, as HLD 04 does.
- The HLD 14 bullet in a machine-consumed list. plan:515 sits in `## HLD impact`, which `/complete-feature` executes, without the "none by this story" that the approved F-X319 plan uses for the same kind of proposal (`.claude/plans/F-X319-design.md`, HLD impact, HLD 14 bullet). Say that the story changes no HLD 14 text and the INT applies the proposal at approval.
- The title carriers. plan:515 names `docs/sprints/BACKLOG.md`, `CURRENT_SPRINT.md` and `SPRINT_PLAN.md`, and implies the HLD 14 heading at `docs/hld/14-development-backlog.md:9430`. It leaves out this plan's own H1 (plan:1) and `features.F-X318.title` in `.claude/scratch/S96.1-run.json`. The F-X319 approval changed both (a524cfe3 adds the retitled plan, and the run state holds the new F-X319 title).
- The backlog sentence. "no longer refuses with a duplicate bookmark id" fits section mode and region rows (plan:98-99). `import_fragment` did not refuse. It returned with a repeated id 1 and `KeepStored` REFs (plan:101). Add "or repeats a bookmark id".

## Nitpicks

- **N1.** plan:542 cites `document.rs:27422-27512` for `canonicalize_bookmark_ids`. At d1d597b7 it is `:27423-27514`, as plan:267 and :428 have it. plan:41 says every `document.rs` line is the d1d597b7 line.
- **N2.** plan:464, A14 gives exact rich values but "Sections the same per section with `-merge-N` parts". The test asserts exact strings. `rev3-proto-run1.log` gives X1 sections `s2 footer1-merge-1.xml` `MailMerge5`, `header1-merge-1.xml` `MailMerge6`, `s4` `MailMerge8` and `MailMerge9`, and X2 the same with header and footer swapped. State them, and the evaluation order.
- **N3.** plan:432 names four fixtures and two reports, and the bullets at plan:438-444 then add the note mark, comment mark, shared-id and cross fixtures and `companion_ids_report` and `cross_report`. Make the opening sentence name all of them.
- **N4.** plan:405, T1 "So the companion loop changes nothing observable there". T1's repeated range holds no main-body bookmark, so preservation cannot move anything in it. The sentence holds for T1. For template repeat in general the Output parity boundary at plan:385 applies. Say that.
- **N5.** plan:428 asks for the `field.rs` anchors to be "read as cited" at the claim Base. Once F-X319 lands they move: `WORKER` adds 11 net lines in `expand_rich_body` near `:5457-5487` and 16 more around `rich_shared_companions` near `:7468`, so every cited `field.rs` line after about `:5476` moves by 11 and after about `:7480` by 27. Say that the anchors are re-pinned by content after rebasing onto the integrated F-X319, and that the F-X319 doc comment there is the one plan:356 replaces.
- **N6.** plan:376 says Rule 1 parses each fresh copy twice. With the second pass it is three times, through `patch_story_bookmark_names` as well. No new error is reachable, as the bullet concludes.

## Checks that passed

- **D1 coverage.** For chains of any length the joined map holds every part's definitions before the second pass, which K2 confirms through a first-page header. M14 leaves two of the three references dangling there. First-page and even headers take the same `HEADER` and `FOOTER` branch (plan:485), and K2 exercises the first-page relationship. A header shared by two sections is copied and freshened once, because the guard sees the part already written (K3, ids `1`, `3`, `5`, distinct). Repeated imports draw from a state rebuilt from the destination at each import (`field.rs:5577`), so the second copy is distinct (K3 import, both policies).
- **RED legs.** A1 to A6, A10 to A12, the section, region and import legs of A13 and A13 (g) are RED on the predecessor by the logs cited. A14 is RED on the predecessor only through `Target`, and the cross-part rule is discriminated by M14, which leaves the header's `FtrMark` dangling in X1 and the footer's `HdrMark` dangling in X2. That is the right discriminator for that rule.
- **Mutants.** M1 to M14 each name a rejecting A-ID with observed logs and mutated sha256. I reproduced M14's sha256.
- **Rule 2.** `remap_rich_record_companions` builds `occurrence` with `sect_pr = None` (`field.rs:7479-7481`), as `rich_shared_companions` does in `WORKER`, so headers referenced only from the final `w:sectPr` are neither shared nor patched. The record map's keys are names the import allocated, so Rule 2 cannot chain the way D1 does.
- **Semver and errors.** No public item. The newly reachable range-ownership refusal and every changed output are declared (plan:377, :393).
- **HLD.** The HLD 04 sentences compose with F-X319's region row sentence as `WORKER/docs/hld/04-opc-and-packaging.md` writes it. The HLD 10 sentence covers headers, notes and comments for `import_fragment`.
- **Hash harness.** `generate_all_samples.rs` calls no merge, import, template or building block method, and section 11 calls `Document::append` (`:661-668`). Unchanged is valid.

## Counts

Defects 1, Smells 1, Nitpicks 6.

Verdict: revise
