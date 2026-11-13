# F-X323 design contract pass 3

Reviewer: independent design contract reviewer, S96.1, the author of pass 2. I did not write the draft.

Subject: `F-X323-design.md`, sha256 a76c488054c5056e197b36ced05d5481bd75415899b29d23d77f53fce3a0a92a, draft revision 3 of 2026-11-13. Revision 2 is `F-X323-design.rev2.md`.

Pins. Canonical `sprint/s96.1` is f32b593f, the plan's pin. `git diff d1d597b7 f32b593f` leaves `crates/rdocx/src/document.rs`, `docs/hld/03-architecture.md`, `.claude/plans/F-X306-design.md` and `.claude/plans/F-X286-design.md` unchanged and changes `crates/rdocx/src/field.rs`. I re-read every `field.rs` line the plan cites at f32b593f (`:3460` to `:4402`, `:5298`, `:14095`, `:14099`, `:28615`, `:28670`, `:28680`, `:28683`) and each reads as cited. The INT decision is on canonical at d6fe39bc, `docs/sprints/CURRENT_SPRINT.md`, "F-X323 scope includes the unsavable-edit memo". I also read the F-X301 worker `rdocx-s961-f-x301-claude` at bff8a037 and its composition commit bd166993, the `f323r3-*` logs and `probes/probe_f323_rev3_memo.rs`.

Runs. One `git archive f32b593f` export at `/private/tmp/s961-f323-cp3-export` with its own target at `/private/tmp/s961-f323-cp3-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. I appended the drafter's `probe_f323_rev3_memo.rs` and my own probe `fx323_cp3_memo_routes`, ran `cargo test -p rdocx --lib fx323_` on the predecessor, applied `logs/f323r3-proto.diff` with `patch -p1` (clean), and ran the same command and the plan's control filter on the prototype. Both paths were then removed with `rm -r`, and `ls -d` confirms they are gone. No tracked file changed.

## Verdict

0 defects, 0 smells, 5 nitpicks. Approve.

## Pass 2 findings against revision 3

| Pass 2 | Status | Evidence |
|---|---|---|
| D1, stale memo | Closed | The input and its nine legs are in Problem (plan :45-63). The decision is recorded (:22-24, :284) and matches d6fe39bc. The reset sits inside both raw re-parse blocks (:110-117), and the prototype diff puts it exactly there (`document.rs:53831-53834` and `:53997-54001` at the pin). A8 and A9 (:202-203) pin the legs. M5 to M7 (:241) and matrix rows C6 to C8 (:218-220) reject the wrong placements. The policy row (:125) and the rejected `invalidate_layout` alternative (:229) no longer rely on the memo being correct. My predecessor run reproduces `preflight agrees with save false` on the owned, `replace_all` and `replace_regex` legs, and my prototype run turns all three `true` |
| S1, F-X301 composition | Closed | :150-152, :181 and :183. The statement is accurate. See N5 for one count |
| N1, A6 order | Closed | :187 places A6 last |
| N2, grep | Closed | :65 uses the narrowed pattern |
| N3, `commit_template` | Closed | :79 |
| N4, F-X306 cite | Closed | :147 cites `:396-398` |

## The new material, tested independently

- **Coverage of main-part rewrites under the memo.**
  - The two raw re-parse sites are the only in-place main-part rewrites on the replacement routes that leave the memo untouched.
  - The shared story writer `write_story_part` (`document.rs:34965-34967`) goes through `set_story_source_xml`, which recomputes the memo (`:17649-17656`).
  - `content_control.rs:254-256` calls `invalidate_layout`. The comparison candidate reopens (`comparison.rs:1575-1578`). The fragment builders serialize their candidate to bytes (`document.rs:1513`, `:1688`).
  - My probe drove every literal and regex route through the D1 input. On the predecessor `replace_text`, `try_replace_text`, `try_replace_all_expected` and `replace_all_regex` all show preflight accepting an edit whose save fails, and so does an owned batch whose second pair finds nothing (`[1, 0]`). On the prototype all of them agree.
  - `try_replace_all_regex_expected` already agrees on the predecessor, because it reopens before commit (`document.rs:53690`). See N3.
- **A8 discriminates on all three routes.**
  - All three legs are RED on the predecessor and GREEN on the prototype, in my runs and in `f323r3-base-run1.log` and `f323r3-proto-run1.log`.
  - In the logs, M5 flips the owned and `replace_all` legs, M6 flips the regex leg, and M7 flips `replace_all` and regex while leaving owned agreeing.
  - The owned and literal routes share one site, so no mutant can fail the owned leg alone.
- **C3 to C6 and the "no already-correct outcome changes" claim.**
  - The reset only empties the memo, so the next read is the same compute an unprimed or reopened document runs. C3, C4 and the reopen column show that compute already agreeing with the save.
  - C5 and C6 keep acceptance on the fixture. My probe adds two primed controls with an unrelated third text box `Zed` replaced by `Zee`.
  - A refusing pair (One/One) keeps refusal before and after.
  - An accepting pair (One/Two) keeps acceptance before and after, with only `memo_set` moving to false.
  - The plan's control filter passed 57 on my prototype (56 existing plus the one appended probe whose name contains `replace`), which matches the drafter's 58 with two probes.
- **Mutants M5 to M7.** These are complete for every under-reset placement: one per site, and the owned-only `invalidate_layout`. The untested placements are over-resets, such as an unconditional reset or a reset in `finish_staged_candidate`. Those only cost a recomputation and cannot give a wrong answer.
- **HLD 03 line 307.** The anchor sentence reads as quoted at f32b593f, inside "Owned publication and causal paths" (from `:305`). The new clause is true. See N4 for a precision point.
- **F-X301 statement.**
  - bd166993 is a merge of 6283bf73, which has the same `document.rs` as f32b593f.
  - Its `document.rs` hunks are at `:54454`, `:55139`, `:55207` and `:55715`, plus tests from `:81126`, `:93169` and `:99252`. None touches the memo, the staging helpers or either raw site.
  - `F-X301-microscope-pass-2.md` reads 0 defects, 0 smells.
  - The registry rides the carried engines, as stated.

## Nitpicks

- **N1.** Plan :13, :53-61, :203 and :213-221. "C1" to "C6" name both the memo fixture legs (Problem table and A9) and the first six Test matrix cases. For example, matrix C6 is the literal raw pass, while A9's C6 is `replace_regex` Two to Three. Rename one set, for example M-C1 to M-C6 for the memo legs.
- **N2.** Plan :24 and :284. "The INT records the decision on canonical at approval" is out of date. It is recorded at d6fe39bc. Cite that commit and section.
- **N3.** Plan :164. `try_replace_all_regex_expected` reopens before commit (`document.rs:53690`) and agrees with the save on the predecessor. It is covered by the fix, but it was never stale. A short note keeps a writer from expecting RED there.
- **N4.** Plan :251. The raw re-parse block runs whenever the raw pass changed any text-bearing part, so a header-only text box replacement also resets the memo. Plan :223 says so. The HLD clause "a text replacement that rewrites the main part and re-parses it" is true but narrower than the trigger. Consider "including a text replacement whose raw pass rewrites a text-bearing part and re-parses the main part".
- **N5.** Plan :152. The hunk at `:81126` inserts 155 lines. 158 is the cumulative shift after it, including the three lines from the `:55715` hunk. The point about re-pinning by content stands.

## Counts

Defects 0, smells 0, nitpicks 5.

Verdict: approve
