# F-X285, microscope, round 28 candidate

**Reviewed**: /private/tmp/claude-501/s/460090609288/scratchpad/f285-candidate-r28.patch, sha256 4e073008a4dee19a57c5ff687eaa145784e0583e77ffeccd3cee81ed761c7b18. I applied it to d83b30367 in a fresh worktree, /private/tmp/s961-mscope-r28: 13 files, 4464 insertions, 375 deletions. After every mutant and probe was restored, `git diff` there still hashed to the same sha256.
**Verdict**: 0 defects, 2 smells, 2 nitpicks

## Defects

None. I found no input on which the round 28 code lets a declaration carrying whitespace escape detection.

## Smells

### S1, the self-closing element half of the whitespace report is unpinned
`crates/rdocx-oxml/src/text.rs:1041` and `:1052`, with the oracle shapes at `crates/rdocx/src/comments.rs:9837` and following lines, and the test at `crates/rdocx/src/document.rs:120924`

The whitespace report runs for both `Event::Start` and `Event::Empty`. But every whitespace shape in the tests sits on a start tag: the oracle's TAB, LF and CR guard shapes `<w:p ...><w:r>...</w:r></w:p>`, and every case of the cheap path test, `<w:p{declaration}>`.

- **Surviving mutant `ma`.** The report runs only for start tags: `|| !empty && element...`, where `empty = matches!(event, Event::Empty(_))`. The cheap path test, the oracle and the encoded alias test all pass. Log: r28mm/mut-ma.log.
- **The mutant is wrong behaviour.** Under the same mutant, I changed the oracle's TAB shape to the self-closing `<w:p xmlns:q="urn:x y" xmlns:r="urn:x\ty" q:a="1" r:a="1"/>`. The oracle then fails in the unrelated header and own header owner placements. The parent read returns `Ok(())`, while the complete read refuses with "duplicate expanded root attribute `a`". So a self-closing paragraph root carries the round 26 S2 fault back. Log: r28mm/probe-ma.log.
- **Positive control.** With the product code unchanged, the same self-closing shape passes the oracle under the existing pin (451, 126, 88, 38, 36). Log: r28mm/probe-orig.log.

A self-closing variant of one whitespace shape, or a self-closing case in the cheap path test, closes this at no cost to the pins. The round 27 review killed an Empty-skipping mutant of the whole admission arm. This one skips only the whitespace report, which round 28 added.

### S2, A285-26's "keeps the parent read" half is only partly pinned
`crates/rdocx-oxml/src/text.rs:1053-1057`, `crates/rdocx/src/document.rs:120924`, plan row `.claude/plans/F-X285-design.md:494`

A285-26 says a TAB, LF or CR outside a declaration value keeps the parent read. The cheap path test covers that only between elements, in text and after the XML declaration. No test puts a TAB, LF or CR inside a tag's attribute region but outside a declaration value. Two such places are a non-declaration attribute value and the separators of attributes written one per line, which pretty-printed XML does. Two mutants survive every related test, including the cheap path test, the oracle and the alias test:

- **`mb`** drops `namespace_declaration(attribute.key.0) &&`, so whitespace in any attribute value triggers the fallback. Log: r28mm/mut-mb.log.
- **`md`** replaces the declaration parse with `element.attributes_raw().iter().any(whitespace)`. Log: r28mm/mut-md.log.

Both mutants send a reply on a part such as `<w:p w:rsidR="0\t0">`, or one with attributes split across lines, to the complete read. A fault outside the parent's bounds then refuses where the user's "validate parent only" decision says the reply succeeds. That breaks no invariant from I1 to I4, because the fallback is the base outcome. It does contradict A285-26 and silently shrinks the relaxation.

Discriminating cases are cheap. I added `(" w:rsidR=\"0\t0\"", "a", false, 0)` and `("\n xmlns:q=\"urn:x\"\r\n w:rsidR=\"00\"", "a", false, 0)` to the cheap path test's `cases`. Both pass on the candidate (r28mm/probe-orig.log), and the test then fails under `mb` (r28mm/probe-mb.log) and under `md` (r28mm/probe-md.log).

## Nitpicks

- `docs/hld/03-architecture.md:3337` and `CHANGELOG.md:520`: both say "one tokenizer pass over every story part" sends the reply to the complete read, including for a reference in a declaration value. A reference is found by a second tokenizer pass, run on a part that holds `&` (`crates/rdocx/src/document.rs:11528-11548`). The plan's I2 paragraph at line 611 states this correctly.
- `crates/rdocx-oxml/src/text.rs:1053`: the prefilter on raw attribute bytes changes only cost. Removing it changes no outcome, and no counter sees it. The doc comment at text.rs:1024, plan line 611 and the loop audit at plan line 550 describe it as part of the cheap path, but only the second-pass count is pinned. Record only, in line with the accepted bench decision.

## Probes of the round 28 rewrite

- **Escape routes.** I checked each escape route the brief lists, and none lets a declaration carrying whitespace escape detection:
  - **Every element is visited.** The report is evaluated on every start and self-closing event of the whole part, including the root, elements inside nested flows, and elements the limited read skips. Story sources are whole parts: the serialized main part and the raw header, footer and note bytes (`document.rs:37857-37925`).
  - **Line breaks inside a tag.** Attributes split across lines put LF or CR into `attributes_raw`, so the declarations of that element are parsed.
  - **Declaration order.** It does not matter, because each element's whole attribute list is scanned and the result is OR-accumulated.
  - **Errors.** An admission error anywhere returns `Err`, and the caller maps that to true.
  - **Values are read raw.** `attribute.value` is the raw value, so a character reference to TAB goes to the `&` arm.
  - **Normalization set.** quick-xml 0.41.0 `is_xml10_normalization_char` is exactly TAB, CR, LF and `&`, and `XmlVersion::Implicit1_0` takes that path.
- **Callers honour the bool.** The only caller is `story_source_needs_complete_read` (`document.rs:11525`), and it ORs the bool into its answer. The typed read calls only `admit_story_event` and `admit_element_attributes`, both unchanged in shape. Non-reply listings pass `parent = None`, so `parent.filter` never runs the pass, which keeps I4.
- **Counter test.** It discriminates the `&` prefilter, as the round 28 `no-cheap-path` log shows, and it catches a report forced to false. It does not discriminate S1 or S2.
- **Docs and citations.**
  - **Citations.** Every `crates/...:line` citation and every bare "at N" citation in the added plan, HLD and CHANGELOG lines points at the item it names. I checked 35 file citations and about 30 bare ones. Plan lines 153, 163, 180, 611, 617, 623 and 627, and F-X268 lines 769, 773, 775 and 1004, say what the record claims.
  - **Shape count.** The oracle makes 57 `add(` calls, two of them in a loop that runs twice, so it lists 59 shapes, as A285-34, plan lines 623 and 627, and HLD 03 say.
  - **Review rounds.** No code or test comment names a review round.

## Mutants run

The source was restored after each mutant and checked by cmp. The final `git diff` sha256 equals the patch.

| Mutant | Tests | Result |
|---|---|---|
| `ma`, whitespace report only on `Event::Start` | cheap path, oracle, alias | Survives (S1) |
| `ma` with a self-closing oracle TAB shape | oracle | Fails: parent read Ok, complete read refuses |
| `mb`, whitespace in any attribute value | cheap path, oracle, alias | Survives (S2) |
| `md`, any TAB, LF or CR in the raw attributes | cheap path, oracle, alias | Survives (S2) |
| `mb` and `md` with the two added cheap path cases | cheap path | Both fail |
| Unmutated, with the probe shape and the added cases | cheap path, oracle | Pass, and the pin holds |

## Not found

| Aspect | Result |
|---|---|
| correctness | Nothing new beyond S1 and S2, which are test gaps |
| contract | I1 to I4 hold on the candidate |
| panics | None new |
| ooxml | No serialization order change |
| structure | No new trait, generic or wrapper |

I did not re-report the accepted decisions. I did not read or run the five excluded tests. Every test ran by exact name. The probes and logs are in /private/tmp/claude-501/s/460090609288/scratchpad/r28mm/.

**Verdict: NOT CLEAN**
