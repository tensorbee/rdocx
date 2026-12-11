# F-X285 round 28 contract review findings

Patch: f285-candidate-r28.patch, sha256 4e073008a4dee19a57c5ff687eaa145784e0583e77ffeccd3cee81ed761c7b18. I checked the hash and found it equal to git diff in /private/tmp/s961-f285-perf-1. I applied the patch to my own worktree at d83b30367 and built it with --locked --offline --jobs 2 and RUST_MIN_STACK=8388608. Evidence is in r28c/.

## What was checked and held

- **Named tests are green on the candidate** (r28c/green.log, 10 passed).
  - The oracle printed (451, 126, 88, 38, 36) and its pin passed.
  - The other nine passed:
    - the encoded alias test
    - story_source_whitespace_outside_declarations_takes_no_reference_scan
    - the nested flow test
    - A285-37, A285-38 and A285-21
    - the skip test, the hint test and the listing skip test
  - A285-36, many_root_attributes_are_admitted_in_linear_probes, passed in the rdocx-oxml binary.
- **Mutations (r28c/mut.out, logs m-*.log).** I reran these 13 recorded mutations. Each one exits 101 on its pinned test, and each source was restored and checked by cmp. The git diff hash of the tree was the same before and after.
  - no-lf and no-cr: both the cheap path test and the oracle fail. The record names only the oracle for these two, which understates the coverage.
  - no-cheap-path
  - no-whitespace
  - no-default-xmlns
  - all-ids
  - no-select
  - reach-no-first
  - uncounted-attribute-scan
  - uncounted-nesting
  - uncounted-inline-marker
  - relist-skipped
  - last-marker
- **I1 to I3 probe, base against candidate.** The probe is r28c/probe28.rs, output in probe-base.txt and probe-cand.txt, 384 cases each.
  - Separators: TAB, LF, CR, CR LF, LF LF, plus the controls space, NEL, `&#10;` and `&#13;`.
  - Shapes:
    - a duplicate on the declaring w:p
    - declarations on w:p with the duplicate on w:r
    - declarations split across w:p and w:r
    - a deep w:b duplicate
    - root declarations with the duplicate on w:p or w:r
    - a default xmlns holding whitespace, at the root and deep
    - a whitespace declaration in the footer with a typed fault in the header
    - a default namespace reference to the parent through a whitespace value
    - benign whitespace between attributes, in a plain attribute value and in text
  - Placements: header, footer, body text box, the paragraph after the parent, and the header root.
  - Result: 97 lines differ, and every one is a typed w:sz fault outside the bounds that refused at the base and now replies, saves, reopens and keeps its bytes. That is the permitted relaxation.
  - Every whitespace declaration case gives the same output as the base, in all three of the open, anchor and reply legs.
  - Benign whitespace outside declaration values keeps the parent read, so the relaxation applies.
- **Callers (I4).** admit_story_xml has one caller, story_source_needs_complete_read. Its only caller is the parent.filter closure in story_range_paragraph_sources, which runs only when a parent is set, so no non-reply consumer reaches it.
  - The Err arm and the bool are both handled.
  - The cheap path adds at most one extra attribute parse per element whose raw attributes hold TAB, LF or CR. That is a constant factor, with no asymptotic change.
- **Public API.** The only new public item is `#[doc(hidden)] pub fn admit_story_xml(xml: &[u8]) -> Result<bool>`. No README, example, CLI or wasm file changed.
- **Documents.**
  - Counts: 59 shapes and (451, 126, 88, 38, 36) agree across A285-34, plan lines 623 and 627, HLD 03, HLD 12, the backlog and the code.
  - Every added path:line citation resolves.
  - The CHANGELOG ends with "No action is required."
  - No document claims a timing result. The cost claim rests on the counted cheap path, which matches the evidence.
- **prose_check:** 0 violations.

## Findings

### N1. The declaration filter of the cheap path has no discriminating test

The A285-26 requirement says a TAB, LF or CR outside a declaration value keeps the parent read and runs no second tokenizer pass. The record says admit_story_xml reports only a TAB, LF or CR in a namespace declaration value.

I ran two mutations of the cheap path in text.rs. Each passes both the cheap path test and the oracle (exit 0):

- **decl-filter-dropped:** `declares_whitespace || element.attributes_raw().iter().any(whitespace)`, which reports any TAB, LF or CR in an element's raw attributes. Log m-decl-filter-dropped.log.
- **any-value:** drops `namespace_declaration(attribute.key.0) &&`, which reports whitespace in any attribute value. Log m-any-value.log.

Scenario: a header written with attributes on separate lines, for example `<w:p\n w:rsidR="00112233">`, or with a TAB in a plain attribute such as `w:rFonts w:ascii="A\tB"`, holds a typed fault outside the parent's range.

- On the candidate the reply succeeds, as my probe shows.
- Under either mutation the part goes to the complete read and the reply refuses as at the base. No tracked test notices.

The cheap path test has no element with whitespace between attributes or in a non-declaration attribute value, and the oracle's fixtures have neither. I1 to I3 still hold under the mutations, since the fallback is the base read. Even so, the A285-26 requirement has an untested clause, and the relaxation can silently shrink back.

Fix: add two cases to the cheap path test, `<w:p\n w:rsidR="1">` and an attribute value holding a TAB, each expecting false with 0 scans. Record both mutations in A285-26 and A285-34.

### nit 1. Three F-X268 plan lines state the Q4351 limit without the full-read fallbacks

The round 28 grep claim says every other match is qualified, a user quote, a historical entry or unrelated. These three lines are none of those:

- **Line 773:** "counts that pass's parsed paragraphs, which Q4351 limits to the parent's bounds in header, footer and main body sources".
- **Line 775:** a typed malformed unrelated header paragraph, or one beside the parent in its own owner, "no longer refuse the reply". This is unqualified.
- **Line 805:** "typed values for the parent bounds only after Q4351".

Lines 769, 992 and 1004 of the same plan, and plan line 163, carry the qualification. Scenario: with a TAB in a namespace declaration value in any story part, such a paragraph is read, and its fault refuses as at the base.

Fix: add "outside the full-read fallbacks" to each line.

### nit 2. The from_prepared doc overstates the limit

The doc is at crates/rdocx/src/comments.rs:3755. It opens with "A parent read, for a reply, reads typed paragraph values only for the parent's range and reference". It says nothing about footnote, endnote and comments parts, which are always listed, closed and read whole. It names only a part whose marker scan fails as being read whole.

The story_range_paragraph_sources doc in document.rs states the note and comments rule. A reader of from_prepared alone would conclude that a fault in comment content does not refuse, and it does.

Fix: add the footnote, endnote and comments rule, and qualify the first sentence.

## Verdict

NOT CLEAN (0 B, 1 N, 2 nits)
