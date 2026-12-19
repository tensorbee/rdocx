# F-X427, Correct Word document-grid character pitch units

**Status**: completed
**Sprint**: S98
**Size**: S
**Depends on**: F-266c

## Problem

The single section-grid conversion in `layout_paragraph_with_source_and_table` in `crates/rdocx-layout/src/engine.rs` treats `CT_DocGrid::char_space` as twips. For the negative input `-842`, that gives -42.1 pt instead of -0.20556640625 pt. [PR #460](https://github.com/tensorbee/rdocx/pull/460) proposes the conversion and reports text collapse and page loss. Its patch has no focused test and leaves the erroneous unit in the model comment.

## Spec reference

- HLD08, The section character grid. HLD14, F-266c and F-X427.
- ISO/IEC 29500-1 §17.6.5, [Microsoft's Open XML SDK CharacterSpace reference](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.docgrid.characterspace?view=openxml-3.0.1).
- PR #460 head `71724d6e863c4ec8ca4613d269dcc4819d77e926`, body SHA-256 `20639d84dea9eba781cc3a4611958e9cfbdd7c98ec960b71c970d77b4349cb64`.

## Approach

Divide the signed integer by 4096 in its existing conversion site. Correct the model documentation. Keep the existing type, parsed and written integer, eligibility checks, line pitch and run spacing policy. No public signature changes.

The generated A427-2 source revealed that the direct paragraph Boolean is parsed but absent from `merge_direct_ppr`. Word's native horizontal measures resolve the apparent conflict. Direct paragraph `snapToGrid=false` retained the same character pitch as the default paragraph, while run `snapToGrid=false` removed the character pitch. The [paragraph rule](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.snaptogrid?view=openxml-3.0.1) describes line pitch, and [the Word run rule](https://learn.microsoft.com/en-us/dotnet/api/documentformat.openxml.wordprocessing.docgrid.characterspace?view=openxml-3.0.1) is distinct. Leave the direct paragraph merge and inherited eligibility as they are for this unit correction. A separate authority check on paragraph line pitch remains follow-up evidence, without a corresponding product change here.

## Consumer map

| Rule | Entry points and outputs | Shared policy | Stages |
|---|---|---|---|
| Horizontal pitch | Paragraph layout, positioned text and PDF | Converted grid delta enters `word_character_advance_pt` and the existing plain, hyperlink and segmented run paths. The dedicated ruby base and annotation renderer has no grid scalar | Parse, shape, wrap, paginate, render |
| Eligibility | Section, paragraph and run grid configuration | Existing snap conditions and direct spacing govern each run | Import and reopen with same raw values |

## Behavior contracts and evidence

Keep the signed `Option<i32>` field. Absent and zero contribute 0 pt. `40960` contributes 10 pt, `-842` contributes -0.20556640625 pt and `4096` contributes 1 pt without intermediate rounding. The existing snap-to-characters modes admit the delta. A lines-only grid and run opt-outs retain their no-delta behavior. Direct paragraph opt-out does not remove the horizontal delta in the pinned current Word case. `linePitch` stays in twips. Retain existing effective paragraph, off-grid and story policies.

## Dependency readiness

F-266c delivered the document-grid provider and is done in BACKLOG. The current source applies the conversion after paragraph eligibility and before its common run spacing policy. The OXML parser and writer already store and emit the signed integer directly.

## Acceptance criteria

| ID | Input | Expected result | Local evidence | Final evidence |
|---|---|---|---|---|
| A427-1 | Reporter `-842` synthetic horizontal text and positive `4096` control | Exact signed delta on measured advances, complete visible text and expected horizontal flow | Focused positioned-text test in the existing engine suite | Same-input Word printing PDF and deterministic native renderer |
| A427-2 | Absent/zero, lines-only, direct paragraph and run opt-outs and mixed text/link/ruby base | Existing off-grid paths, raw grid values, line advance and dedicated ruby runs remain unchanged. Direct paragraph and run controls have distinct horizontal behavior. Eligible paths agree on the delta | Existing engine and OXML test carriers | Deterministic harness and normal save/reopen |

## Test matrix

| Case | Input pairs | Discriminates |
|---|---|---|
| C427-1 | Negative, positive and zero signed pitch | Twip conversion, sign loss and premature rounding |
| C427-2 | linesAndChars, snapToChars, lines-only and explicit opt-outs | Accidental changes to vertical line pitch or off-grid behavior |
| C427-3 | Same text under plain, linked or segmented formatting | An alternate consumer that fails to use the same scale |

## Rejected alternatives

- Changing shared twip units would affect unrelated consumers.
- Clamping negative values would discard valid OOXML pitch deltas.

## Test plan

**Test gate**: regression. Extend the existing engine unit carrier with a named test of the located glyph advances and retained layout text. Use an actual Base RED and candidate GREEN for A427-1. Check existing OXML preservation and targeted opt-out tests. The final gate retains the Word and product outputs with pinned fonts and CLI/tool identities. The contributor's WPS corpus counts are supplementary.

## HLD impact

- `docs/hld/08-rendering-spec.md`, The section character grid.
- `docs/hld/12-testing-strategy.md`, regression control with the signed delta.

## Risk routing

Unit conversion, layout, external differential, contributed PR and shared consumer rows. Pin both units and compare actual positioned values in deterministic font mode. Run a focused round-trip of the existing stored form. Final hash deltas must be attributable to grid-bearing inputs.

## Hash harness

Measure during implementation. Any intentional geometry delta must be limited to eligible grid inputs, labelled and independently reviewed.

## Implementation checklist

- [x] Confirm F-266c, build a pinned source and demonstrate the actual Base difference.
- [x] Reconcile the donor conversion, documentation, scoped regressions and HLD.
- [x] Obtain the independent microscope, pass 1, with zero defects and zero smells.
- [x] Run final same-input deterministic CLI and Word PDF comparison, integrated deterministic harness and the full sprint verification union.

## Open questions

No material API or product policy choice remains. The signed units, direct source preservation and current consumer paths were confirmed for design approval on 2026-12-18. Native evidence from Word 16.115.3 build 26112915 confirms the revised direct paragraph scope. For a 16-glyph line, Word's signed inputs change the final horizontal edge by about -3.083 pt and +15 pt for default and direct paragraph-opt-out rows, while the run-opt-out row keeps its zero-delta edge. Reproduce the unit failure against the claimed Base before applying the correction. Final integrated evidence remains pending.
