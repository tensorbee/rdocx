# F-X339, design contract, pass 1 continuation

**Status**: review complete, revision 1 is not approved.
**Reviewer**: independent Codex agent `/root/contract_334`, invoked by the Codex INT.
**Verdict**: 2 existing defects, 1 existing smell, 5 existing nitpicks.
**New findings**: zero defects, zero smells and zero nitpicks.

The reviewed contract is custody draft revision 1,
`~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md`, SHA-256
`95b872d065993be703973ed642d9511fbedd569b80fbd1c6b28ba331d35191f1`.
The original interrupted pass remains unchanged beside it, SHA-256
`7ff5aee0f01be5677d58093691330c87afc551ca122fbd876e7164c264282b82`.
That folder has no `HANDOVER.md`. Its review, plan, scripts and retained logs
were read instead. The original reviewer's executions remain attributed to
that reviewer. This continuation does not claim to have executed its deleted
extra G carrier.

The user has settled the repair choices. D1 must support per-reference scope
and deferral, with no blanket refusal for differing reference contexts. D2
must disclose and pin changed existing outputs in Semver and HLD 10.
Q-F339-1 keeps comments verbatim and requires the HLD 14 entry to agree at
approval. These rulings do not make revision 1 satisfy them.

## Fresh source and execution identity

Evidence is retained in `/private/tmp/s961-f339-codex-c1/` (`R/` below).
A fresh `git archive 36456f3d` export at `R/comp` applied the custody scripts
in the original review's order: F-X331 revision 3 then revision 4, F-X333
revision 3 with `first_story` then revision 4, F-X341 revision 1, and F-X339
revision 1. `composition.json` records each script hash and successful exit.
After formatting, `template.rs` is `b007fc23`, exactly the original reviewed
composition. `comp-restored.json` records the complete five-file identities.
F-X341 revision 2 remains a predecessor composition check for revision 2 of
this story, rather than being silently substituted into this review.

There is one exclusive target, `R/comp-target`. For the fresh Base replay,
the same physical export was restored sequentially to canonical `36456f3d`
for the five changed product files, then restored exactly to the composed
source. A target was never shared between separate trees. No repository
product file, plan, status or commit was changed.

Both scoped executions used an absolute `--manifest-path`, authenticated cwd,
toolchain `1.97.1-aarch64-apple-darwin`, pinned oracle `PATH`,
`--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`,
`CARGO_PROFILE_TEST_OPT_LEVEL=1` and `CARGO_PROFILE_DEV_OPT_LEVEL=1`.
This is semantic evidence only, with no timing, RSS or native application
acceptance claim.

The retained scoped carrier is
`R/comp/crates/rdocx/tests/fx339_review.rs`, SHA-256
`e69b455125fc4d1506f3cc4cc2d5d0c70506764867111506ba9056edf78f8161`.
Both carrier processes completed with actual child exit 0. They print caught
product outcomes, including the defects below. Their process success is not
a claim that those defective outcomes satisfy the contract.

Identified carrier binary SHA-256 values are:

- Composed revision 1: `07ec3fbd64258ca434705f92601218965fc8f239d36c94b84ea99bd9f99e794c`.
- Canonical Base: `1889da30f1a4b03fa78db0a89157479875cd5c745054377f2ef4051d3e86a2d8`.

`comp-producer.json` and `base-producer.json` retain their source and carrier
bindings. The raw logs are `comp-probe.log` and `base-focused-probe.log`.
Each execution produced 49 observations. The original 32 N observations are
byte-identical to their respective custody Base and composed logs. Seventeen
additional observations reconstruct reported G shapes from the partial review.
They are fresh same-input Base/composition comparisons, not an assertion that
the deleted G carrier was recovered.

## Reconstructed composed G observations

| Shape | Canonical Base | Composed revision 1 |
|---|---|---|
| G4b, reference alone in a DrawingML text box inside the range item | Missing-path refusal, unchanged, no callbacks | Renders 5, copied notes `note one` and `note two` |
| G4v, corresponding VML text box | Same refusal | Same rendered values |
| G4d and G4e, the text box itself holding `{{ item }}` | Missing-path refusal, unchanged, no callbacks | Same refusal |
| G6, the header's own range with the note reference, versioned and formatter | Missing-path refusal, unchanged, no callbacks | Renders 5, header callbacks #0 and #1, note callbacks #2 to #4 |
| G7, a body group range around a table cell item range, versioned and formatter | Missing-path refusal, unchanged, no callbacks | Renders 15, referenced notes `A/a1`, `A/a2`, `B/b1` |
| G10c, empty inner array with no other outer body content and no note | `document fragment main body is empty`, unchanged | Same refusal |
| G10d, the same with outer `{{ group.name }}` text and no note | Renders 3, `A`, `B`, `b1` | Same |
| G10e, outer text plus the nested note | Missing-path refusal, unchanged, no callbacks | Renders 11, final referenced note `B/b1` |

These establish the previously unexecuted composed interactions that can be
reconstructed from the report. Its phrase "8 legs" does not enumerate an
eighth distinct extra input beyond the seven named G4b, G4v, G4d, G4e, G10c,
G10d and G10e shapes. No unidentified eighth execution is invented here.
Revision 2 must carry a concrete, complete case inventory rather than reuse
an unexplained count. The additional G6/G7 route observations above are named
separately and actually executed.

## Defects

### D1, note-wide last-reference scope loses actual reference context

`~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md:61`
and `:85` specify the note-wide loop-name map and its use to extend a copy's
scope stack. A later reference overwrites an earlier reference's loop stack.
The allocation then takes deeper deferral from the origin note rather than
the reference that caused that copy.

The fresh composed results reproduce the fault:

- G1 and G1c render 5 whether the outside reference precedes or follows the
  range. The surviving outside reference points to `fn2`, whose text is
  `note ` with an unbound `item`. The exact same Base inputs refuse atomically
  with missing-path errors and no callbacks.
- G2, a flat range before a nested range, renders 8 but its flat copies
  `fn3` and `fn4` hold `note `, rather than `note one` and `note two`.
- G2r reverses those ranges and refuses with a missing-path error, despite
  every eventual reference having an `item` binding.

The original partial review also observed G16, with outer and inner references
to one note, publishing `A/` and `B/` at surviving outer references. That
observation is retained as historical evidence and must be in the repaired
matrix. It is not claimed as a new execution here.

The binding ruling is support, not a conflict guard: derive each copy's actual
scope and remaining deeper deferral from its own reference provenance. Any
surviving outside-range reference must evaluate in the root scope, including
ordinary missing-name refusal. Test G1/G1c with both missing and available root
values, G2 in both orders, G16, and all promised routes. A note-wide multimap
or union that still supplies every copy's deferral is not sufficient.

### D2, existing successful renders change their saved values

`~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md:81`,
`:109`, `:129` and `:212` claim that existing rendered output does not change.
The fresh paired observations contradict that claim:

- G5 supplies root `item: "ROOT"`. Base renders 5 with all three notes
  `note ROOT`. Revision 1 renders 5 with original `note ` and copies
  `note one`, `note two`.
- G5b supplies root `title: "TITLE"` and items with titles `A` and `B`.
  Base renders 5 with all notes `note TITLE`. Revision 1 renders 5 with
  original `note TITLE` and copied notes `note A`, `note B`.

The user accepts the copy's lexical value. Revision 2 must state this rule,
pin these changed successful outputs, and disclose it in Semver, HLD 10 and
release-facing behavior records. Its original-note wording must also account
for D1's surviving outside-range references, rather than always treating the
original as unreferenced.

## Smells

### S1, the newly working reference-owner combinations need contract rows

`~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md:146`
has A7 for row and cell ranges but omits a reference in a text box, a header's
own range, and a body range enclosing a cell range. Fresh G4b/G4v, G6 and G7
above reproduce their new values on the composed source and their atomic
refusals on the Base. Add these cases, values and formatter locations to A7
and the committed regression. The text-box scalar refusal is a separate
F-X338 issue, not evidence that the note-reference case fails.

## Nitpicks

All five existing nitpicks remain for revision 2, with no new nitpick:

- `~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md:197`.
  `integration_test.rs` has no enclosing `mod tests`. Put the new top-level
  test beside F-X329's existing test.
- `~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md:117`.
  The formatter consumer row must include the retained original's callback,
  as A1 and Q-F339-3 already require.
- `~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md:201`.
  The HLD sentence must cover zero copies and names that no scope or root
  holds, while preserving D1's actual outside-range root behavior.
- `~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md:203`.
  HLD impact must name the HLD 14 comments-contract correction. A11 and A6
  must add nested comment/endnote coverage or explicitly justify the chosen
  bounded controls.
- `~/rdocx-temp-custody-20261112/s961-f339-design-1/F-X339-design.md:11`.
  Re-pin to integrated F-X320 by content and retain the F-X341 revision 2
  predecessor-composition obligation.

## Gate evidence and explicitly unperformed work

The Base whole-regression evidence from this reviewer's F-X334 continuation
is applicable without another execution. The current source/config audit at
`fdc6271101b8313f49f6d90906013d97c713a4e8` found no crate, Cargo, toolchain or
`.cargo` delta from its producer Base `2523a3af` or export Base `36456f3d`.
`R/base-reuse.json` and `R/reused-base/` retain the audit and exact records:
2533 passed, zero failed, seven ignored, actual child exit 0, all 2540 named
outcomes retained. That producer used the identical semantic profile and
pinned tools. It is Base evidence, not evidence for the changed composition.

The newly executed composed hash check reported 49 entries matching with
actual child exit 0. `hash-result.json` proves the baseline SHA-256 remained
`a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`.
The unchanged harness's inner Cargo call ran from its authenticated export cwd
through a retained wrapper adding `--locked --offline --jobs 2`. No baseline
was recorded or altered. This does not resolve D1 or D2, since no sample
renders a template.

The original partial review's Base integration result remains attributed:
591 passing, eight ignored, and the two named export-environment failures.
Its interrupted `fix` integration never completed. A later matching Base
attempt in the F-X331/F-X333 review stalled in four LibreOffice cases, and
supplies no replacement aggregate pass. No stalled native case was repeated
here or called passed.

Revision 1 already needs a product and contract revision. Per the INT's
explicit instruction, this continuation does not spend a full mutation or
whole-binary campaign qualifying that rejected source. The following remain
due on revision 2 and its actual landing composition:

- The complete acceptance and route matrix, including all D1, D2 and S1
  discriminators, a last-reference-wins mutant and the original K1 to K8
  dispositions.
- Exact F-X331/F-X333 and F-X341 revision 2 composition, F-X329's pin and
  affected provider tests reconciled to their approved contracts.
- The interrupted standalone `fix` integration, standalone and composed
  whole regression, changed-composition integration and strict clippy.
  Historical drafter logs do not become new executions by this reviewer.
- Standalone repaired-source hash, scoped verification, independent repaired
  contract/implementation review and the final integrated gate with its
  pending native/oracle riders.

The already registered outside findings remain F-X338 for body text-box
scalars and F-X352 for an empty inner range. G4d/G4e and G10c reproduce them
on both fresh sources. They are not new findings or repairs in this pass.

This review ends here. The INT owns the separate revision 2 design phase.
