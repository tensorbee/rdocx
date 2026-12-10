# F-X285, microscope, round 29 delta

**Reviewed**: delta /private/tmp/claude-501/s/460090609288/scratchpad/f285-r28-to-r29.diff, sha256 c4fa6769f64640b09f5c1434c55fe1fabca59c20892d7331ec88f0564a841e6f, 9 files, 296 diff lines. The full patch, f285-candidate-r29.patch, sha256 a79610c0b4b136addf18ec4efe5f60de8013585c7514e5037679936093398030, was applied to d83b30367 in /private/tmp/s961-mscope-r29. After the mutants the `git diff` sha256 still equalled the patch, and the worktree was then removed.
**Verdict**: 0 defects, 0 smells, 2 nitpicks

## Round 28 findings, checked fixed

- **S1, fixed.** The cheap path test at `crates/rdocx/src/document.rs:120960-120967` adds a self-closing `<w:p xmlns:q="urn:x y" xmlns:r="urn:x\ty" q:a="1" r:a="1"/>`. It expects true with 0 reference scans. The case discriminates: the raw values differ, so admission accepts the element, and only the whitespace report makes the answer true. The oracle adds the same shape at `crates/rdocx/src/comments.rs:9850-9853`. I reran mutant ma, which makes both tests fail. The cheap path test fails at document.rs:120966. The oracle has the parent read Ok and the complete read refusing with "duplicate expanded root attribute `a`" in four placements: the unrelated header, the own header owner, the footer and the body text box. Log r29mm/mut-ma.log.
- **S2 and contract N1, fixed.** The cases `(" w:rsidR=\"0\t0\"", "a", false, 0)` and `("\n xmlns:q=\"urn:x\"\r\n w:rsidR=\"00\"", "a", false, 0)` are at document.rs:120945-120946. I reran mb and md. Each fails the cheap path test at document.rs:120953 (left true, right false), and the oracle passes under both. Logs r29mm/mut-mb.log and r29mm/mut-md.log.
- **Nits, fixed.**
  - HLD 03 at 3337-3344 and CHANGELOG at 520 now say the admission pass finds the whitespace and a second pass, run only on a part holding `&`, finds the reference.
  - F-X268 lines 773, 775 and 805 carry "outside the full-read fallbacks".
  - The from_prepared doc at comments.rs:3755-3764 limits the read to header, footer and main body sources and states the note and comments rule.
  - The prefilter note is in text.rs:1027-1028 and plan line 611.
  - The round 28 grep claim carries a dated correction at plan line 860.

## Reruns

| Run | Result |
|---|---|
| green, both exact names | 2 passed, so the oracle pin (459, 126, 88, 38, 36) holds |
| ma | exit 101, both tests fail |
| mb | exit 101, the cheap path test fails and the oracle passes |
| md | exit 101, the cheap path test fails and the oracle passes |

After each mutant, text.rs was restored and checked by cmp. The final `git diff` sha256 was a79610c0...8030, unchanged. prose_check reported 0 violations. My run matches the implementer's r29mut.out and run29.out.

## Scope of the delta

The only non-test product edits are doc comments: `crates/rdocx-oxml/src/text.rs:1027-1028` and `crates/rdocx/src/comments.rs:3755-3764`. The comments.rs hunks at 9848 and 10254 fall inside `mod tests`, which starts at 6591. The document.rs hunks fall inside `mod tests`, which starts at 64172.

## Docs

- **Counts.** The oracle makes 58 `add(` calls, two of them in a loop that runs twice, so it lists 60 shapes. "60" and (459, 126, 88, 38, 36) agree in plan lines 502, 538, 623 and 627, HLD 03:3361, HLD 12:5668, backlog 19161 and the code pin at comments.rs:10257. The remaining 451 and 59 mentions are historical round entries, at plan lines 858 and 861.
- **Citations.** Every shifted citation resolves:
  - text.rs: 1033 admit_story_xml, 1071 attribute_namespace, 1097 repeats_expanded_name, 1133 admit_element_attributes, 1196 RootAttributePlan::read
  - comments.rs: 3778 from_prepared, 3819 UNCLOSED refusal, 3869 project, 3902 the expect, 3961 reply_boundary, 4616 comment_anchor_snapshots_selected
  - No unshifted citation into the moved ranges remains.
- **Evidence logs.** The probe claim checks out: r29-probe.log shows both reads refusing identically in all eight placements.

## Nitpicks

### N1, "its inputs hold neither" is imprecise
`.claude/plans/F-X285-design.md:538`, which the amendment repeats in its item 2

The plan says mb and md leave the oracle passing "since its inputs hold neither". The oracle's TAB, LF and CR guard shapes do hold a TAB, LF or CR in their raw attributes, inside declaration values. They already fall back, so mb and md do not change their outcome. A precise wording: no oracle input holds a TAB, LF or CR in its attributes outside a declaration value.

### N2, ragged line wrap
`docs/hld/03-architecture.md:3338`

"complete read of every paragraph value," sits alone on a short line, left over from the edit. It is cosmetic.

## Not found

The delta introduces no product logic, panic, ooxml or structure change. I did not re-review the r28 content. I did not read or run the five excluded tests, and every test ran by exact name. Probes and logs are in /private/tmp/claude-501/s/460090609288/scratchpad/r29mm/.

**Verdict: CLEAN**
