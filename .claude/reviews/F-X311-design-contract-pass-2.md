# F-X311, design contract, pass 2

**Reviewed**: draft revision 3 `/private/tmp/s961-f311-design-1/F-X311-design.md`, sha256 1b5f9276e90eb2c3ebff3210a1145b114546cd5250d631ef30e2036d67b6c64a. The previous revision, `F-X311-design.rev2.md`, has sha256 6958759d. Source pinned at 7059ba6e, canonical bb20f40f.
**Reviewer**: claude independent design reviewer
**Verdict**: 0 defects, 0 smells, 3 nitpicks

## Pass 1 disposition

| ID | Status | Evidence |
|---|---|---|
| D1 | Closed | A7, A8, A10, A11 and A13 are labelled additive API checks with "Not a predecessor RED" (`F-X311-design.md:220`, `:223`, `:226`). `:228` names the Python legs `url_direct`, `url_block_control` and `url_order` as the semantic predecessor RED, with A9 as the Native predecessor control. The test plan splits the regression and additive rows (`:267-268`). This matches `.claude/commands/start-feature.md:48-50` |
| S1 | Closed | Both checked variants now return the private helpers' `Result` (`:101-104`, `:125-129`). Neither contains a reachable `.expect`. A13 (`:226`) and mutant N5 (`:270`) discriminate, and the rejected option (b) is recorded at `:255` |
| N1 | Closed | `:208` cites F-X312 `**Depends on**: F-X311` at `docs/hld/14-development-backlog.md:9363` |
| N2 | Closed | `:274` and `:292` name `/verify --full` step 10, the patched workspace dry run and the 10 MiB assertion |
| N3 | Closed | `:44` limits the claim to parameters that write a target and explains `Hyperlink.__new__` |
| N4 | Closed | `:288` extends the F-X311 spec reference with the two edited paragraphs |

## Defects

None.

## Smells

None.

## Nitpicks

### N1. A9 pins only the start of the infallible panic text

The coordinator asked that the refactor keep the panic text exact. By source it does. `Result::expect` formats `"{msg}: {err:?}"`. The original (`crates/rdocx/src/document.rs:43128-43129`, `:43158-43159`) and the proposed `.expect` on the helper (`F-X311-design.md:93-94`, `:117`) use the same `msg` and the same `Error` value, so both give `an in-memory document can install a hyperlink relationship: Other("relationship id range is exhausted")`. That is the text the Python probe recorded (`:63`).

A9 (`:222`) only asserts that the payload contains the prefix. A helper that maps or wraps the admission error would change the Debug suffix and still pass. Assert the whole payload string, so A9 pins what C8 (`:243`) claims.

### N2. The predecessor export for A9 must exclude the additive tests

`:267` runs A9 "on a predecessor export". All three Native tests share the `rdocx` lib test binary, and the checklist adds them together (`:309`). If that export contains the A7, A8, A10, A11 and A13 tests, the binary does not compile, and A9 cannot run on the predecessor. Revision 2 said the two new-API tests are removed in that export, and revision 3 dropped the note. Restore it.

### N3. The hash harness paragraph overstates its byte-identity evidence

`:300` says the harness samples "pass only valid URLs to the unchanged infallible functions". It also says the refactor's byte identity is shown by "A8, A11 and the existing controls". Neither holds:
- `crates/rdocx/examples/generate_all_samples.rs`, which the harness runs (`scripts/hash_harness.py:319-330`), calls neither `append_hyperlink` nor `add_hyperlink_relationship`.
- A8 and A11 compare the checked and infallible writers within the fixed source.
- The named controls (`document.rs:86637`, `:86661`, `:86695`) assert semantics, not predecessor bytes.

The predecessor byte evidence for `add_hyperlink_relationship` is A2, whose Python body route reaches exactly that call and whose digests must equal the predecessor wheel's. `append_hyperlink` has no predecessor byte comparison. Restate the paragraph accordingly, or record a valid `append_hyperlink` digest in A9, which runs on both sources.

## Q-S961-INT-12 judgement

F-X311 does not need to cover the Python `PanicException` on an exhausted relationship range under its current scope.
- **Not a character defect.** Q-S961-INT-08 and the backlog entry (`docs/hld/14-development-backlog.md:9355-9357`) cover a non-XML character accepted and then failed at save. The exhaustion case is neither: no character is involved, and it does not accept and then fail. The probe reports the panic with unchanged bytes (`F-X311-design.md:63`).
- **F-X311 leaves it unchanged.** On a Body route the binding stages the relationship (`crates/rdocx-py/src/paragraph.rs:614`) before the new URL check. An exhausted document therefore still panics before any character refusal, whatever the URL. The plan states this (`F-X311-design.md:63`, step 3 at `:171`).
- **The repair needs its own placement decision.** Moving the staging call to a fallible variant would reorder the tooltip and two-level refusals that A3 pins (`:251`, `:328`).
- **The surface is wider than hyperlinks.** Infallible picture and image facades also panic on the same fixture by contract (`crates/rdocx/src/document.rs:77647-77700`), so a Python exhaustion story would need its own writer inventory.

Routing it separately, as the plan recommends, is correct.

## Verified facts

- **Helper refactor keeps the infallible behaviour.**
  - At 7059ba6e, `add_hyperlink_relationship` (`crates/rdocx/src/document.rs:43153-43164`) clones for staging, invalidates layout, `.expect`s the admission, registers the pending relationship and commits.
  - `append_hyperlink` (`:43123-43146`) does the same and then pushes a paragraph only when the last block is not a paragraph.
  - The proposed helpers keep those statements in order, with `?` in place of the `.expect` (`F-X311-design.md:106-114`, `:132`).
  - An admission error returns before `commit_staged_mutation` and before the paragraph push, so `self` is unchanged and no paragraph is created, as in the original, where the panic also fires before both.
  - The infallible functions keep their signatures and success outputs and panic at the same point with the same text.
- **No new public surface.**
  - The helpers have no `pub` (`F-X311-design.md:106`, `:132`), and no item named `stage_hyperlink_relationship` or `stage_appended_hyperlink` exists today.
  - The only new public items are the two `try_` methods required by Q-S961-INT-09 and Q-S961-INT-10.
  - The infallible functions gain one doc sentence each and nothing else.
- **A13 discriminates.**
  - The fixture exists as cited: `rId4294967295` added with `add_with_id`, reopened with `Document::from_bytes`, bytes compared through `package.write_to` (`crates/rdocx/src/document.rs:77647-77663`).
  - `Error::Other` displays as its bare string (`crates/rdocx/src/error.rs:60-61`), so the exact `relationship id range is exhausted` comparison is correct.
  - The revision 2 shape (mutant N5) panics, which fails the test. A helper that committed before the admission would change the package bytes. The bad-URL leg proves the character check precedes staging.
- **Mutants.** The Native mutants N1 to N5 and the Python mutants M1, M3 and M4 keep the targets verified in pass 1. N5 is new and maps to A13.
- **Unchanged parts.** The Python placement, the eight-step order, the A12 row list, the writer inventory, the semver statement and the HLD 10 anchors are unchanged from revision 2 and were verified in pass 1. The HLD 04 addition (`F-X311-design.md:285`) now also states the exhaustion behaviour of the checked variants, consistent with A13.

## Not completed

- No build or test was run. The exhaustion probe log `logs/exhausted-fixed-r3.json` was cited by the plan and not re-read or re-executed in this pass.
