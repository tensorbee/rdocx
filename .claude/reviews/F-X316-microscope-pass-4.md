# F-X316, all aspects, pass 4

**Reviewed**: the uncommitted diff in worker `rdocx-s961-f-x316-claude`, branch `work/f-x316-claude`, Base 14f006d0. 4 files, +2050 −38. `git diff` sha256 is c823b504525349f2faa6286c271ca3c124143799386c286df233cddeccf37ef0 and equals the frozen `F-X316-impl.diff`. File hashes match `file-shas.txt`: field.rs b38a6324, integration_test.rs f7b79bdf, HLD 04 d33eca64, HLD 10 b4546ea3. The HLD files are unchanged since pass 2. Earlier passes: `F-X316-microscope-pass-1.md` (0f886063), `-pass-2.md` (06f93f36), `-pass-3.md` (2944b6ce).

**Verdict**: 0 defects, 1 smell, 0 nitpicks

D1 is closed for notes and comments. The one copy route the section closure still does not follow, header and footer parts, is recorded as S1. On that route the importer's own behaviour already decides the visible result, so the output does not regress against the predecessor.

The reviewer is not the writer and changed no tracked file. Evidence read:
- `logs/d3-*`
- `mutants/RESULTS-d3.txt` and `mutants/RED-legs-d3.txt`
- every `mutants/d3-M*.diff`, checked against its saved `field.d3-M*.rs`
- `scripts/`
- the progress file

One discriminating build was run. A `git archive 14f006d0` export with the worker's `field.rs` (b38a6324) and one probe test lived under `/private/tmp/s961-f316-mic4-probe`. It had its own target, toolchain 1.97.1, `--locked --offline --jobs 2` and `RUST_MIN_STACK=8388608`. The probe ran twice in the same target, the second time with one added case. The directory was removed with `rm -r` afterwards (3.5G). Evidence is kept in `reviews/mic4-evidence/`:
- `f316_mic4_probe.rs` (sha256 1ed87ac3)
- `f316_mic4_probe-run1.log` (45816db4)
- `f316_mic4_probe-run2.log` (16441d03)

## Defects

None. D1 is closed. The derivation is under "Copy routes derived from the importer" below.

## Smells

### S1, header and footer parts reached from a fragment's section break are outside the companion closure
`crates/rdocx/src/field.rs:7489`

A fragment paragraph that carries section properties brings its `w:headerReference` and `w:footerReference` targets along. They are copied through the main-body part closure (`discover_fragment_part_closure`, `field.rs:6406-6409`) under `-merge-N` names. A header can hold REF fields and anchors. The companion closure starts from note and comment references only (`field.rs:7489-7561`), so a later record's header copy never receives the section map.

Observed on b38a6324, in both cases with three records whose fragment has a mid-body section break and a header holding a REF field and an anchor:
- **P7, the header names the fragment's own bookmark `Target`** (`f316_mic4_probe-run1.log`). Both `mail_merge_rich` and `mail_merge_sections_rich` leave `Target` dangling in every header copy. The cause is upstream of this story: the importer's identity map is built from the body, note copies and comments only (`identity_xml`, `field.rs:6662-6684`). It never renames header story references even for a single record. Both modes therefore return the same broken reference, and this is not a section-mode divergence.
- **P8, the template holds bookmark `Mark` and each fragment header names `Mark`** (`f316_mic4_probe-run2.log`). `mail_merge_rich` resolves each record's header to that record's own `Mark`. In sections mode the body marks are `Mark`, `MailMerge1`, `MailMerge4` to `MailMerge7`. The headers of records 2 and 3 (`header1-merge-1.xml`, `header1-merge-2.xml`) still name `Mark`, so they resolve to record 1's copy rather than their own. The same input in a note is renamed to the record's own copy by the closure, so headers and notes now behave differently.

The predecessor dropped later records' header copies and aliased record 1's header, which also resolves to record 1's `Mark`. So P8 is not a regression. It is an incompleteness of the same closure on a route that the importer copies but does not remap. The HLD 04 clause names only notes and comments, so the HLD stays accurate.

Resolution options. Either:
- add the header and footer parts referenced from the record's body section breaks to the closure, patching them as whole parts, or
- file an F-ID that covers the importer's missing header identity remap (P7) together with this section-mode follow-up (P8). Fixing P8 alone would leave P7's dangling references in place, so the second option is the coherent one.

## Nitpicks

None.

## Copy routes derived from the importer

Derived from `import_fragment_content_with_state` (`field.rs:5783` onward), not from the probe shapes. For each route: what it copies, whether it can hold a REF field or `w:anchor`, and whether the section closure follows it.

| Route | Importer source | Holds REF or anchor | Section closure |
|---|---|---|---|
| Main body content | the fragment body | yes | body remap, `remap_rich_body_content` |
| Notes referenced from the body | `fragment_note_references(&dependency_xml)`, `field.rs:6108` | yes | followed, body to notes |
| Notes referenced from notes | `field.rs:6230` | yes | followed, notes to notes (M11, `A6c nested note`) |
| Notes referenced from comments | `field.rs:6117` | yes | followed, comments to notes (M12, `A6c note in comment`) |
| Comments referenced by markers in the body and in companions | `fragment_dependency_companions`, `field.rs:5928`, `:7890-7921` | yes | followed, body, notes and comments to comments (M10, `A6c comment in note`) |
| Replies reached through `commentsExtended` `paraIdParent` | `selected_fragment_comment_ids`, `crates/rdocx/src/comments.rs:2472-2518` | yes | followed, `field.rs:7530-7559` (M13, `A6c reply by parent link`) |
| `commentsExtended`, `commentsIds`, `commentsExtensible`, `people` | comment import (`comments.rs:3811-3832`, `:4243-4267`) | no. They hold para ids, durable ids, dates, done flags and author records only (`CT_CommentEx` is `para_id`, `para_id_parent`, `done`, attributes), with no runs | not needed |
| Header and footer parts from a fragment section break | part closure, `field.rs:6406-6409` | yes | not followed, S1 |
| Images, charts, embedded workbooks, OLE and package parts, diagrams, custom XML stores | part closure and `binding_stores` | no Word field or `w:anchor` content. Chart and diagram text is DrawingML, and the rest are opaque payloads | not needed |
| Styles and numbering | collision maps | no | not needed |

Text boxes inside drawings travel inside the body, note or comment XML that holds them, so they are covered by the route that carries them.

## Not found

- **Reply selection.** Each time a comment joins the selection, the new step looks up that comment in the destination model, collects every `w14:paraId` of its paragraphs, and queues each comment whose `commentsExtended` entry names one of them as `paraIdParent` (`field.rs:7530-7559`). This is the importer's rule, which uses `para_ids` (`comments.rs:2530-2532`) and repeats until stable (`:2491-2516`). The step sits inside the fixpoint, so replies to replies are reached. The destination links are the importer's remapped ones (`comments.rs:1274-1288`), so they point at the record's own comments.
- **Template exclusion for replies.** Queued replies go through the same dequeue check (`field.rs:7515`). A template comment is excluded before it is expanded, so its replies are never queued through it. A template reply with its own body markers is in `shared_comments` directly. Imported comments always take fresh ids. M9 covers the comment exclusion as a whole.
- **Termination.** The reply step only pushes onto `pending_comments`, and every dequeue passes the `comments.insert` check first, so the loop still ends.
- **P6 and M13 discriminate.**
  - `d3-red-run1.log` ran 0f4b98cb with test f7b79bdf. It is RED in exactly `A6c reply by parent link`, with records 2 and 3 dangling `MailMerge2` and `MailMerge3`. `A6c reply with markers` is GREEN there.
  - The reply leg's helper (`integration_test.rs:32398-32472`) reads `commentsExtended` directly and follows `paraIdParent` from each section's referenced comments. It does not reuse the product closure.
  - M13 removes the reply push and is RED only in that leg.
- **Other evidence.**
  - `d3-green-final.log` ran b38a6324 and f7b79bdf: 46 leg lines, 1 passed, and the 19 digest lines still equal `digests-predecessor.txt`.
  - Every `d3-M*.diff` equals its saved mutant file, and each run restored b38a6324. M1 to M12 keep their sets, with M4, M5 and M7 adding the reply legs where expected.
  - Controls 14, 4 and 2 pass, clippy, fmt and prose exit 0, and the harness reports 49 entries matching.
- **HLD.** The HLD 04 clause "REF fields and anchors in the notes and comments they imported follow those renamed bookmarks" (`docs/hld/04-opc-and-packaging.md:2191-2193`) is now accurate for every note and comment route. It makes no claim about headers. The HLD 10 sentences are unchanged and accurate.
- **Panics, structure.** No new `unwrap`, `expect` or unchecked indexing on caller input. The reply step adds no type, trait, generic, module, file or public item.
