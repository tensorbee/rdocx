# F-X331 design contract review, pass 4 continuation

**Reviewer**: independent Codex agent `contract_331_333`.
**Reviewed**: custody draft revision 4, sha256 `d684f086d9dd93a1a17b5febea419eac6fff08a056a5b8f470e4fcb0e4bed67b`.
**Verdict**: 0 observed defects, 0 smells, 1 retained nitpick. Incomplete, not an approval.

This continues the stopped claude review without assuming its identity or
claiming its unfinished commands. The original partial record is preserved in
custody. `DESIGN/` means `~/rdocx-temp-custody-20261112/s961-f331-f333-design-1/`.
`RUN/` means `/private/tmp/s961-f331-333-codex-c4/`.
There is no `HANDOVER.md` in this custody story folder. The top-level handover
and both original partial pass 4 records were read before work resumed.

## Source and execution identity

The export is `git archive 36456f3d`. Its crate sources are identical to the
prior review's F-X320 Base `049d7aad`. F-X331 was reconstructed by applying
`r3/proto/f331r3-apply.py`, then `r4/proto/f331r4-apply.py`, followed by rustfmt.
The three changed source files have these hashes:

| File | sha256 |
|---|---|
| `rdocx/src/field.rs` | `d661d72efef17e15e8187d22fd21b10b29151687bb9e89404c47e33e8e825873` |
| `rdocx/src/template.rs` | `f8c1710f6cbc6f2cee5ad20938a030a587d1329698d1a7ff167050073a344bf8` |
| `rdocx/src/document.rs` | `075a539d53b387acddd65671e180cddc6416d8b5f4ecf17d30e2cf4839eea0f5` |

All cargo commands used toolchain 1.97.1, `--locked --offline --jobs 2`,
`RUST_MIN_STACK=8388608`, and this export's exclusive target. The completed
semantic comparisons used `CARGO_PROFILE_TEST_OPT_LEVEL=1`. Later commands also
set `CARGO_PROFILE_DEV_OPT_LEVEL=1` and included the pinned oracle bin on PATH.
The INT authorized the profile change for semantic evidence only. No timing,
RSS or native acceptance claim follows from it. The interrupted default-profile
attempt is retained separately as `default-profile-partial-*`, without a pass.

`RUN/completed-review-evidence.json` records source, artifact and log hashes.
No canonical product source, plan, status or baseline was changed by this pass.

## Completed observations

| Check | Actual result |
|---|---|
| Original 126-leg probe on Base and F-X331 | Each matches its custody revision 4 log on every original leg |
| F-X329's own test on F-X331 | Actual refusal of its old expectations. Both assertion vectors contain 70 rows, exactly 44 differ. All 70 printed outputs match `DESIGN/r4/logs/i331-fx329-worker.log` |
| Normal `reference_switches_are_whole_words_and_a_hyperlink_target_is_not_followed` unit test | 1 passed, actual child 0 |
| Base regression, shared independent F-X334 execution | 2533 passed, 0 failed, 7 ignored, actual child 0 |
| F-X331 regression | 2533 passed, 0 failed, 7 ignored, actual child 0. All 2540 per-test outcomes equal Base |
| F-X331 bounded integration successor | 586 passed, 1 expected F-X329 failure, 8 ignored, 6 filtered. All 595 observed outcomes equal Base except that documented expectation change |
| HXE, empty quoted target, and HXS, target split across instruction elements | Targets and anchors remain unchanged on versioned and legacy routes |
| HXU, uppercase switch | The second copy names `MailMerge1`, the first and outside reference keep `Loop`, on both routes |

The shared Base regression was not accepted on aggregate counts alone. Its
successful artifact sha256 is
`76ec7ebdc37a3a7953243f00839b9b91a12c198d7fb5219b83a91548e0e1daba`, its log sha256
is `a918c86e850ba60786454d20e02eb40c28d168016335fc117a7ad8ba5ed61555`, and all
358 entries in source manifest
`793c0c6da6a92805065ddcf26f5b4ad5a5974cd0f31404209a87ba6b6bdecad4` match
`36456f3d`. The configuration matches. Receipts, log and per-test outcomes are
copied under `RUN/shared-base-regression/`, with the independent authentication
in `RUN/shared-base-regression-authentication.json`.

## Integration exclusions and oracle limits

This is combined per-test coverage, not an unqualified successful whole-binary
execution. The initial Base integration attempt completed 587 passes, 8 ignored
and six environment failures. Four lacked the oracle PATH, and two are the
documented git-checkout and built-CLI limitations of an archive export.

With the oracle PATH corrected, all 597 non-oracle outcomes were observed:
587 passed, 8 ignored and the same two export failures. The four LibreOffice
conversion children then remained sleeping at zero CPU for more than six
minutes. Each had its own profile, no conversion output, and no profile-file
change after 13:28:45 UTC. The owned process group was interrupted and every
exact PID was confirmed gone. `RUN/base-oracle-stall.json` preserves the actual
inputs and profile-file hashes. These four outcomes remain pending. Historical
F-X334 pass 3 oracle successes are attributed context, not a completed result
of this attempt.

The successor integration command used these exact `--skip` names:

```text
f267_table_style_conditional_tests::every_conditional_table_region_matches_word
f269_section_page_semantics::section_page_semantics_match_pinned_libreoffice_render
odt_reader_matches_pinned_libreoffice_structure
theme_and_embedded_font_tests::public_authored_theme_and_fonts_match_pinned_word_resolution
legacy_forms_and_building_blocks::cross_consumer_render_fallback_before_empty_assignment
public_authoring_conformance_harness::sanitized_public_authoring_fixture_passes_every_conformance_stage
```

The four oracle fixtures exercise authored table styles, section layout,
theme/fonts and ODT import. Their constructors, input builders and oracle
commands are unchanged. They invoke neither template repeat import nor the new
reference-slot remapping. F-X333's credit is activated only by template copy
records and the expanded-owner publication loop. The two export failure
preconditions are also unchanged. This justifies carrying those exact cases
separately, not dropping them or recording a pass. Final integrated oracle and
native acceptance remain due.

## Defects

None observed in F-X331's completed comparisons. The composed F-X333 defects
are recorded separately in its continuation review.

## Smells

None found.

## Nitpicks

- `DESIGN/F-X331-design.md:308`, Q-F331-4 still reads open although the INT
  registered F-X348. Reconcile that answer, the inventory at line 112 and the
  outside-scope note at line 299. This retains the original pass 4 nitpick and
  is not a newly discovered product finding.

## Remaining required evidence

- M1 to M3, M5 and M6 render kill sets were not rerun in this continuation.
- The switch-reader unit test under M4, M7 and M8 was not run. The normal
  unit test passed, which does not replace those mutation observations.
- The hash harness on the reconstructed F-X320 successor is still unrun here.
- The four external oracle cases and final sprint/native riders remain pending.

The INT directed this joint pass to end when an actual composed defect was
confirmed, preserving remaining old-prototype work for the revised source.
No mutation campaign was executed after that finding. The prior independent
observations of M4, M7 and M8 render behavior remain attributed to the original
partial review, not presented as new executions.

The Microsoft copy rule was checked against
[Microsoft Support](https://support.microsoft.com/en-us/word/troubleshoot-bookmarks).
It supports keeping the original bookmark when copying within one document.
Applying that rule to a template's first replacement copy is the plan's product
decision. Word 16.115 A11 remains informative and unperformed by this reviewer.

Correctness, contract closure, panic boundaries, OOXML preservation, evidence
provenance and structure were examined. No additional finding was established.
