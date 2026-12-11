# F-X316, all aspects, pass 3

**Reviewed**: the uncommitted diff in worker `rdocx-s961-f-x316-claude`, branch `work/f-x316-claude`, Base 14f006d0. 4 files, +1869 −38. `git diff` sha256 is d3b0597960cedae637c9ea8efa00a564bea2517489127eda803771c73d926186 and equals the frozen `F-X316-impl.diff`. File hashes match `file-shas.txt`: field.rs 0f4b98cb, integration_test.rs 45b1628a, HLD 04 d33eca64, HLD 10 b4546ea3. The HLD files are unchanged since pass 2. Passes 1 and 2 are `F-X316-microscope-pass-1.md` (0f886063) and `-pass-2.md` (06f93f36).

**Verdict**: 1 defect, 0 smells, 0 nitpicks

The reviewer is not the writer and changed no tracked file. Evidence read:
- `logs/d2-*`
- `mutants/RESULTS-d2.txt` and `mutants/RED-legs-d2.txt`
- every `mutants/d2-M*.diff`, checked against its saved `field.d2-M*.rs`
- the progress file

One discriminating build was run. A `git archive 14f006d0` export with the worker's `field.rs` (0f4b98cb) and one probe test lived under `/private/tmp/s961-f316-mic3-probe`. It had its own target, toolchain 1.97.1, `--locked --offline --jobs 2` and `RUST_MIN_STACK=8388608`. It was removed with `rm -r` afterwards (3.5G). The probe and its log are kept in `reviews/mic3-evidence/`: `f316_mic3_probe.rs` (sha256 4bffb149) and `f316_mic3_probe-run1.log` (sha256 735dc98a).

## Defects

### D1, retained: a reply comment that the importer copies through its parent link is still left stale
`crates/rdocx/src/field.rs:7513`

The closure in `remap_rich_record_companions` follows four marker routes: body, note and comment references to notes, and to comments (`field.rs:7488-7530`). The importer copies one more route. `selected_fragment_comment_ids` (`crates/rdocx/src/comments.rs:2472-2512`) adds every comment whose `commentsExtended` `w15:paraIdParent` names a paragraph of an already selected comment, and repeats until stable. That is how a reply without its own body markers is imported. `import_fragment_comments_staged` keeps that link in the destination (`comments.rs:1274-1288`). The section closure never reads `commentsExtended`. A record's reply therefore keeps the import-time bookmark name after the section remap renames the body bookmark. This is the pass 1 invariant failing on a new input, so the ID is kept.

Observed on 0f4b98cb (`reviews/mic3-evidence/f316_mic3_probe-run1.log`). Each fragment is built the same way:
- it has body bookmark `Target` and one body comment
- `Document::reply_to` adds a reply to that comment
- the reply's text holds `REF Target \h` and an anchor

| Case | Reply markers | `mail_merge_rich` | `mail_merge_sections_rich` |
|---|---|---|---|
| P5 | The reply keeps the body markers that `reply_to` writes | Every output ok | Body marks `MailMerge1`, `MailMerge4`, `MailMerge5`. Every reply reference ok |
| P6 | The reply's own markers are removed from the body, so only the parent link reaches it | Every output ok. The importer copies the reply and its REF names `MailMerge1` | Body marks `MailMerge1`, `MailMerge4`, `MailMerge5`. The reply REF and anchor name `MailMerge1` ok, `MailMerge2` dangling and `MailMerge3` dangling |

P5 shows the marker route works. P6 is an input that the importer accepts by design and that `mail_merge_rich` handles correctly. Sections mode returns `Ok` with dangling references in records 2 and 3.

Repair direction: when a comment is selected, also select the comments whose `commentsExtended` entry names one of its paragraph ids as `paraIdParent`, and iterate with the rest of the fixpoint. That mirrors `selected_fragment_comment_ids`. Apply the template-shared exclusion to replies as well. A reply to a template comment is template-held and must stay out of the selection. The test helper `companion_references` (`integration_test.rs:32005`) walks the same marker closure, so a P6-shaped leg needs to check the reply directly rather than through the helper. Until this closes, the HLD 04 clause "REF fields and anchors in the notes and comments they imported follow those renamed bookmarks" (`docs/hld/04-opc-and-packaging.md:2191-2193`) still overstates the behaviour by this one route.

## Smells

None. Pass 2 S1 is closed:
- `A6c shared comment` discriminates the comment exclusion, and M9, which drops only that exclusion, is RED there alone.
- `A6c comment in note` discriminates the notes-to-comments link, and M10 is RED there alone.

## Nitpicks

None. The pass 2 progress nitpick is resolved: "Changed areas" now names the closure helper and the changed return.

## Not found

- **Closure against importer, marker routes.** The importer selects:
  - notes from the fragment body (`field.rs:6108`)
  - notes from its comments (`:6117`)
  - notes from notes (`:6230`)
  - comments from the body and from note companions (`:5925-5933`)

  The section closure covers each of these and also the comment-to-comment marker link (`:7488-7530`). The pass 2 shapes now resolve in the test (`A6c nested note`, `A6c note in comment`), and so does P5. The only route left is the reply link in D1.
- **Footnotes against endnotes, and separators.** Selected notes are keyed by `(StoryKind, i32)`, and each kind's part is read once into its own entry map (`field.rs:7489-7511`). A footnote and an endnote with the same number are distinct, and spans are applied only inside the part of the same kind (`:7531-7561`). Separator and continuation entries (`-1`, `0`) are scanned into the map but are never selected, because nothing in a record references them.
- **Termination.** Every dequeued note or comment passes an `insert` into the `notes` or `comments` set before it can enqueue more (`:7490`, `:7514`). The id space is finite, so the loop ends. The comment entry map is built once and the note parts once per kind.
- **Template-shared exclusion at every link.** The exclusion is tested at the point where each candidate is dequeued (`:7490`, `:7514`), so it applies whether the candidate came from the body, a note or a comment. An excluded entry is never expanded, so its own children are not reached through it. Imported entries always get fresh ids, so an imported entry can never be mistaken for a shared one. `A6c shared` and `A6c shared comment` with M8 and M9 confirm both halves.
- **`rich_companion_entries` scope.** A span opens on each depth-1 `Start` element that carries a `w:id` and closes on its matching `End` (`:7603-7675`). That is one entry per `w:footnote`, `w:endnote` or `w:comment`. A depth-1 element without an id opens nothing. References are collected only inside an open entry, and a note reference whose id does not parse as `i32` is skipped. The same scanner reads each note part directly and the comment model's serialized XML. Edits come from the wrapped part and are applied only inside selected spans after the `checked_sub` offset correction, as in pass 2.
- **Legs and mutants.**
  - `d2-red-run1.log` ran 15f5c051 with test 45b1628a. It is RED in exactly `A6c nested note` and `A6c note in comment`, with `A6c comment in note` and `A6c shared comment` GREEN, as the writer states.
  - `d2-green-final.log` ran 0f4b98cb and 45b1628a: 44 leg lines, 1 passed, and the 19 digest lines still equal `digests-predecessor.txt`.
  - Each `d2-M*.diff` equals its saved mutant file, and every run restored 0f4b98cb.
  - M1 to M8 still meet their sets. M9 to M12 are each RED in only their own leg: M9 in `A6c shared comment`, M10 in `A6c comment in note`, M11 in `A6c nested note`, M12 in `A6c note in comment`.
  - Controls 14, 4 and 2 pass, clippy, fmt and prose exit 0, and the harness reports 49 entries matching.
- **HLD.** The HLD 04 clause is accurate for every marker route and becomes fully accurate once D1's reply route is followed. The HLD 10 sentences are unchanged and accurate.
- **Panics, structure.** No new `unwrap`, `expect` or unchecked indexing on caller input. `RichCompanionEntry` is a private record that removes a parallel-tuple shape, and it has one consumer. No trait, generic, module, file or public item is added.
