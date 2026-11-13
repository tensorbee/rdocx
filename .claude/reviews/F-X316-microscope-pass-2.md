# F-X316, all aspects, pass 2

**Reviewed**: the uncommitted diff in worker `rdocx-s961-f-x316-claude`, branch `work/f-x316-claude`, Base 14f006d0. 4 files, +1604 −38. `git diff` sha256 is 2c0d85e9a5d328b068a769b743de3751c2f934869fe9fd9709a90e4b77f3eee5 and equals the frozen `F-X316-impl.diff`. File hashes match `file-shas.txt`: field.rs 15f5c051, integration_test.rs 379805bb, HLD 04 d33eca64, HLD 10 b4546ea3. The worktree was rechecked unchanged after the review. Pass 1 is `F-X316-microscope-pass-1.md` (sha256 0f886063). The INT clarification is canonical 7e39bc80.

**Verdict**: 1 defect, 1 smell, 1 nitpick

The reviewer is not the writer and changed no tracked file. Evidence read: the D1 section of `F-X316-progress.md`, `RUNS.json`, `logs/d1-*`, `mutants/RESULTS-d1.txt`, `mutants/RED-legs-d1.txt`, every `mutants/d1-M*.diff` against its `field.d1-M*.rs`, and the pass 0 diff.

One discriminating build was run. A `git archive 14f006d0` export with the worker's `field.rs` (15f5c051) and one probe test lived under `/private/tmp/s961-f316-mic2-probe`, with its own target, toolchain 1.97.1, `--locked --offline --jobs 2` and `RUST_MIN_STACK=8388608`. The directory was removed with `rm -r` afterwards (3.5G). The probe and its log are kept in `reviews/mic2-evidence/`: `f316_mic2_probe.rs` (sha256 86daae94) and `f316_mic2_probe-run1.log` (sha256 a412f4f3).

## Defects

### D1, retained: a later record's note that the body does not reference directly still keeps the import-time bookmark name
`crates/rdocx/src/field.rs:7479`

The repair selects the notes to patch only from the record body's own note references (`fragment_note_references(&xml)` over the record content, `field.rs:7479`, filtered at `:7484`). The importer copies a wider closure. It follows note references found inside copied notes (`field.rs:6230`) and inside the fragment's comments (`:6117`). Notes reached either way are imported for every record, receive the import-time bookmark map, and are never patched by the section remap. Their REF fields and anchors keep names that the section remap has renamed away. This is the same invariant as pass 1 D1 failing on new inputs, so the ID is kept.

Observed on 15f5c051 (`reviews/mic2-evidence/f316_mic2_probe-run1.log`). Each case uses three records over a `Body` field template, and each fragment has body bookmark `Target`:

| Case | Fragment shape | `mail_merge_rich` | `mail_merge_sections_rich` |
|---|---|---|---|
| P1 | The body references footnote A, footnote A references footnote B, and B holds `REF Target \h` and an anchor | Every output ok, `MailMerge1` | Body marks `MailMerge1`, `MailMerge4`, `MailMerge5`. The footnote REF and anchor name `MailMerge1` ok, `MailMerge2` dangling and `MailMerge3` dangling |
| P2 | A body comment references a footnote, and the footnote holds the references | Every output ok | Same dangling `MailMerge2` and `MailMerge3` |
| P3 | The comment markers sit inside a body-referenced footnote, and the comment holds the references | Every output ok | Every reference ok (`MailMerge1`, `MailMerge4`, `MailMerge5`) |

P3 confirms that the comments-in-notes path the writer added works. P1 and P2 return `Ok` with dangling cross-references in records 2 and 3, the output pass 1 D1 described.

Repair direction: build the record's note and comment set as a closure that matches the importer's. Start from the record body, add the notes those notes reference, add the notes the selected comments reference, and add the comments the selected notes reference, iterating until nothing new is added. Keep the template-shared exclusion on every step. Fold P1 and P2 into A6c or a sibling leg.

Until this closes, the new HLD 04 clause "REF fields and anchors in the notes and comments they imported follow those renamed bookmarks" (`docs/hld/04-opc-and-packaging.md:2191-2193`) overstates the behaviour for P1 and P2. The wording itself is acceptable once the closure is complete.

## Smells

### S1, two branches of the repair have no discriminating leg
`crates/rdocx/src/field.rs:7521`, `crates/rdocx/src/field.rs:7593`

- The comment half of the template-shared exclusion, `comments.retain(|id| !shared_comments.contains(id))` (`:7521`), is not reached by any leg. A6c shared (`integration_test.rs:32121`) holds a template note, not a template comment. M8 drops both exclusions at once and goes RED only through the note half. A mutant that drops only the comment exclusion would stay GREEN. The probe's P4 shows the fixed source is right: a template comment holding `REF Mark` still names `Mark` after a three-record sections merge. Without the exclusion, record 2's map (`Mark` to `MailMerge1`) would retarget that shared comment to record 2's copy.
- The comment collection inside `rich_note_entry_spans` (`:7591-7597`), which covers comments referenced from a record's notes, is not reached by A6c either, because A6c places its comment in the body. Probe P3 shows it works. Removing that collection would leave every leg GREEN.

Both are correct today. Neither can be shown to fail if reverted, so the gate does not prove them. A leg for each, or the probe's P3 and P4 shapes added to A6c, closes this.

## Nitpicks

- `F-X316-progress.md:198-202` in custody. "Changed areas" still lists only the pass 0 functions and does not name `remap_rich_record_companions`, `rich_note_entry_spans` or the changed return of `remap_rich_body_content`. The completion metadata will be drawn from it.

## Not found

- **Exactly once, own entries only.** For each later record the companion step runs once, right after that record's body remap, in the same loop (`field.rs:5240-5249`). Record 1 is skipped. Edits are computed over the whole wrapped note part and applied only when they fall inside one of the record's own entry spans (`:7497-7516`). Every bookmark name is unique across the merge, so record k's map cannot match a name held only by another record. Reverse splicing keeps the earlier offsets valid. The comment patch replaces only the selected comment slots by id (`:7542-7550`). Template-shared notes and comments are excluded (`:7484`, `:7521`).
- **`rich_note_entry_spans` scope.** Depth counting opens a span only on a `Start` element at depth 1, the note entries under the part root, whose `w:id` is in the selected set. It closes the span on the matching `End` back at depth 1 (`:7556-7616`). Empty entries open nothing. Nested `w:id` elements fall through to the comment marker branch. The offsets line up with the wrapped part because `wrap_fragment_companion` only prepends `FRAGMENT_COMPANION_OPEN` (`:7746-7751`), and edits inside the wrapper are dropped by `checked_sub`.
- **A later record's note naming a template bookmark.** By source, the import map covers only bookmarks the fragment itself defines, so a fragment note that names template bookmark `Mark` keeps `Mark` at import. The section map then renames it to record k's own copy of `Mark`. That matches body REF behaviour (A6a) and the per-record result of `mail_merge_rich`, so it is the intended rename, not a wrong one.
- **Template-shared exclusion.** The shared sets come from the template body (`field.rs:5231-5239`). Imported notes and comments always take fresh ids from the destination part, so an imported entry can never share an id with a template-referenced one. A6c shared covers notes, M8 confirms it, and probe P4 confirms comments. The test gap is S1.
- **Comment model consistency.** The patch uses only `bookmark_names` with `drop_paragraph_identities` false, so paragraph ids and `commentsExtended` links are untouched. `extra_xml` is cleared in the selected copy only. The reparsed comments replace slots by id and set `comments_dirty`, the same typed route the importer uses (`import_fragment_comments_staged`). A6c and probe P3 reopen with resolving references.
- **Region rows.** `remap_rich_body_content` behaves as before and its region caller (`field.rs:5460` at pass 1, now discarding the returned remap) is unchanged, as the INT clarification scopes it out.
- **Evidence.** `d1-red-run2.log` ran ad4c6eeb (the pass 1 fixed source) with test 379805bb and is RED in A6c only, records 2 and 3 dangling `MailMerge2` and `MailMerge3`. `d1-green-final.log` ran 15f5c051 and 379805bb: 40 leg lines, 1 passed, and the 19 digest lines still equal `digests-predecessor.txt`. Every `d1-M*.diff` equals the diff of its saved mutant file, and each run restored 15f5c051. M1 to M6 still meet their plan sets. M7 is RED in A6c and M8 in A6c shared. Controls 14, 4 and 2 pass, clippy, fmt and prose exit 0, and the harness reports 49 entries matching.
- **HLD.** The HLD 04 style sentence (`04-opc-and-packaging.md:2189-2190`) is now accurate. The pass 1 reflow nitpicks are resolved, and the long code span in HLD 10 keeps its own line. A8 (c) parity stays outside the test, as the INT clarification records. The pass 1 custody log nitpick is superseded by `d1-green-final.log`.
- **Panics, OOXML, structure.** No new `unwrap`, `expect` or unchecked indexing on caller input. Offsets use `checked_sub`. Note parts are patched in place without reordering. Two private helpers and one changed private return type, no new type, trait, generic, module, file or public item. The flat path is unchanged since pass 1.
