# F-X285 round 27 contract review findings

Patch: f285-candidate-r27.patch, sha256 260ee4ba4e34d6b7e7c975a64485486a5b5a59d7ba06c2ea95ddef0756b0cf9c, verified. It is identical to `git diff` in /private/tmp/s961-f285-perf-1. It was applied to my own worktree /private/tmp/s961-contract-r27. The base was /private/tmp/s961-contract-r27-base at d83b30367. Probes and logs are in /private/tmp/claude-501/s/460090609288/scratchpad/r27c/.

## What was checked and held

- **Named tests on the candidate.** All pass, log r27c/named-cand.log and r27c/named-oxml.log. The tests were:
  - the oracle, which prints (435, 126, 88, 38, 36)
  - the encoded alias test and the nested-flow test
  - A285-36, A285-37, A285-38 and A285-21
  - the three round 26 tests: skips_unrelated_malformed_paragraph_in_the_parent_owner, keeps_model_hints_past_unread_paragraphs and reply_parent_listing_skips_owners_that_do_not_overlap_the_markers

  The full rdocx-oxml lib suite passes, 1543 tests.
- **Mutations.** I reran them myself with r27c/mut.sh. Each source was restored, and the tree hash was unchanged afterwards. Every recorded mutant fails its pin:
  - no-whitespace and no-default-xmlns fail the oracle, and no-default-xmlns also fails the alias test.
  - all-ids, no-select, reach-no-first and reach-no-last fail their round 26 tests.
  - A285-36 uncounted-attribute-scan fails with 0 probes.
  - A285-37 uncounted-nesting fails with 0 comparisons.
  - A285-38 uncounted-inline-marker fails with 0 comparisons.
  - A285-21 relist-skipped and the nested-flow last-marker mutant both fail.
  - Logs are r27c/m-*.log.
- **Alias test on base.** A verbatim copy of the encoded alias test, including the new default namespace case, passes on the d83b30367 build, log r27c/alias-base.log. So its expected errors are the base outcomes.
- **I1 to I3 probe, base against candidate.** The probe is r27c/probe27.rs, and its output is in r27c/probe-base.txt and r27c/probe-cand.txt. It has 88 cases with a body parent and the shape in a header, a footer or a body text box:
  - Whitespace duplicate declarations with TAB, LF, CR, CR LF, `&#9;`, `&#32;`, NEL and NBSP, placed on a paragraph root, a run root, a deep element and the part root.
  - Benign whitespace declarations, and a default xmlns with whitespace.
  - The default `xmlns` with an encoded reference to the parent, an encoded range start, an unrelated id and a plain reference.
  - A `w:sz` fault, with and without a whitespace declaration.

  The only differences are the three intended relaxations, a plain `w:sz` fault outside the bounds. On the candidate each of those saves, reopens and keeps its bytes. Every whitespace and default-xmlns shape matches base exactly: the reply outcome, the error text, unchanged state, comment_anchor and open-resave. A `w:sz` fault in a part that also holds a whitespace declaration refuses as on base, through the fallback.
- **I4.** The guard adds at most one more O(bytes) pass, and only on a part holding `&`, TAB, LF or CR. comment_anchor and open-resave are identical in all 88 probe cases.
- **Consumer map citations.** All 44 cited lines were spot checked, and every one is correct. The plan :611 and :617 citations are correct.
- **Public API and SemVer.** The only new `pub` item is `#[doc(hidden)] pub fn admit_story_xml`. No README, example, CLI or wasm file changed.
- **CHANGELOG.** It ends with "No action is required."
- **prose_check.** 0 violations.

## Findings

### N1. The LF and CR arms of the new whitespace guard have no discriminating test

story_source_needs_complete_read matches `b'&' | b'\t' | b'\n' | b'\r'`. The oracle's only whitespace shape uses a TAB.

I ran the mutant `matches!(byte, b'&' | b'\t')`, which drops LF and CR (r27c/own-tab-only.json, log r27c/m-own-tab-only.log). The oracle and the alias test both pass with it.

The same mutant breaks I1 and I2. In r27c/probe-tabonly.txt, `<w:p xmlns:q="urn:x y" xmlns:r="urn:x<LF>y" q:a="1" r:a="1">` succeeds in a header, a footer or a body text box. So do the CR, CR LF and run-root variants. The reply saves, while base refuses with "duplicate expanded root attribute `a`".

The fix is to add an LF case and a CR case to the oracle's guard shapes, or to the alias test. That changes the pinned counts.

### N2. Some scope statements still lack the full-read fallback qualification

Round 27 qualified A285-16, A285-17, A285-8 and plan:180. Two statements were missed:

- **Row A285-18, plan:486.** It says "Inside the listed owners only the parent's range and the flows nested in it are closed and read". It also says, of a parent in a header, footer or main body owner, "unrelated paragraphs before and after it in its own owner and flow are neither closed nor read, and a typed malformed one does not refuse the reply". Neither sentence names the fallbacks.
  - Scenario: the parent is in a header, the same header part holds `xmlns:q="urn:x<TAB>y"` anywhere, and a later paragraph has `w:sz w:val="x"`. The I2 guard sends the part to the complete read, which reads that paragraph and refuses. The probe's "sz fault + ws decl" header row shows this refusal on the candidate, matching base.
- **Decisions row "Q4351 scope", plan:426.** It says "Typed values and namespace closing are limited to the parent's range ..." with no fallback qualification.

The round 27 entry at plan:851 and item 4 of the review record say a grep found every remaining claim qualified. That is not accurate for these two places.

### nit 1. Stale shape count at plan:623

The text reads "which the differential oracle checks for every relaxed input among its 55 listed shapes". The oracle now lists 57 shapes. A285-34, HLD 03, HLD 12, the backlog and plan:627 all say 57. The "55 shapes in all" at plan:732 is a historical round 12 entry, so it is fine.

### nit 2. The loop audit entry for text.rs omits the whitespace arm

At plan:762 it says that story_source_needs_complete_read "also refuses a declaration value holding a reference". Since round 27 it also falls back on a literal TAB, LF or CR. This is a current-state audit line, not a round entry, so it should name all four bytes.

### nit 3. The acceptance evidence rows do not record the round 27 additions

- **Row A285-26 evidence, plan:530.** It lists the root and the five decoys but not the new default `xmlns` case. Its mutation column omits r27-mut-no-default-xmlns.log.
- **Row A285-34 mutation column, plan:538.** It omits r27-mut-no-whitespace.log.
- **No A285 requirement row states the whitespace fallback.** A285-26 still says "a namespace declaration with an encoded value".

The round 27 entry records all of this, but the matrix does not.

### nit 4. A CHANGELOG clause misreads on the default-namespace and whitespace fallbacks

The I2 sentence says the tokenizer pass "sends the reply to the complete read, which refuses exactly as before, when ... a namespace declaration ... whose value holds an entity or character reference or a literal tab, line feed or carriage return". Read naturally, it says such a part makes the reply refuse.

- Scenario: a header holds `<w:p><w:r><commentReference xmlns="...200&#54;/main" w:id="777"/></w:r></w:p>`, or a benign `xmlns:q="urn:x<TAB>y"`. The reply falls back and succeeds, on base and on the candidate alike (probe rows "default enc unrelated id" and "benign ws decl").
- Fix: "which behaves exactly as before".

## Verdict

NOT CLEAN. There are 0 B, 2 N and 4 nits.
