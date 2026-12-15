# F-X413d, Match Word tracked-changes and comment-balloon PDF rendering on convert_1000

**Status**: completed
**Sprint**: S96.2
**Size**: L
**Depends on**: F-X413c

## Problem

On `neurotic_docx_bench` 2026-12 `convert_1000`, `rdocx` suffers two massive drops specifically on documents with tracked changes and comments:
1. **Commented documents (`122` docs)**: `with_comments_clean` (`26` docs) drops to `41.60` vs `jubarte` `77.86` (`+36.26` gap), and `with_comments_tracking` (`96` docs) drops to `42.33` vs `jubarte` `75.52` (`+33.19` gap). Word scales the page and draws a right-hand markup margin with comment anchor highlights, connector lines and comment cards/balloons, whereas `rdocx` does not match Word's comment-margin layout.
2. **Tracked-changes documents (`436` docs)**: `rdocx-0.17.0-markup` (`--revision-view tracked`) scores `56.41` vs `#1` `docx-editor` `76.97` (`+20.56` gap), and default `rdocx-0.17.0` drops to `43.62` because `--revision-view accepted` hides tracked changes by default whereas Word's PDF export shows markup when revisions are present.

Closing these two gaps on top of `F-X413c`'s clean-document parity is what pushes overall `convert_1000` ITT mean past `80.0` (`#1` overall ahead of `docx-editor` `79.43` and `jubarte` `78.35`).

## Spec reference

- `docs/hld/08-rendering-spec.md`, "Word revision views".
- `docs/hld/10-bindings-spec.md`, "CLI rendering options".
- `docs/hld/12-testing-strategy.md`, "The Word render fidelity gate".

## Approach

All edits stay inside existing `rdocx-layout`, `rdocx` and `rdocx-cli` modules (no new crate, trait or feature flag):
1. **Word-style comment margin and balloons (`crates/rdocx-layout/src/paginator.rs`, `engine.rs`, `input.rs`)**:
   - Inspect Word's oracle PDFs for `with_comments_clean` and `with_comments_tracking` in `convert_1000` to pin exact markup-area scaling ratio, right-margin track geometry, comment highlight color/opacity, dashed/solid anchor connector lines, author/date header typography, reply nesting and overflow handling.
   - Render Word-faithful comment balloons in the markup margin when comments are present in tracked/markup view, leaving comment-free documents untouched.
2. **Word-style tracked-changes presentation (`crates/rdocx-layout/src/engine.rs`, `paginator.rs`, `table.rs`)**:
   - Match Word's All Markup presentation on `w:ins`, `w:del`, `w:moveFrom`, `w:moveTo`, `w:rPrChange`/`w:pPrChange` and table row/cell insertions/deletions: left-margin revision change bars, per-author underline/strikethrough styling and colors, formatting-change balloons (when markup margin is active), and deleted paragraph mark handling (`w:pPr/w:rPr/w:del`) so paragraphs merge/split identically to Word in tracked view.
3. **CLI default revision-view alignment (`Q-S962-09`)**:
   - Confirm whether `rdocx-cli convert` should keep `--revision-view accepted` as default (relying on the `--revision-view tracked` lane in `neurotic_docx_bench`, matching `docxide-pdf --markup`) or align default `convert` to show markup when revisions/comments exist (matching Word's own Save-as-PDF default so both `rdocx` and `rdocx-markup` lanes score at the top).

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Word tracked-changes and comment-balloon rendering | `Document::to_pdf_with_options`, `Document::render_pages_with_options`, `rdocx_layout::layout_document`, `rdocx-cli convert` | `rdocx-layout` owns `RevisionView` projection, revision bars and comment-margin layout | Clean docs (unaffected), `tracking_without_comments`, `with_comments_clean`, `with_comments_tracking` |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Comment margin scaling & balloons | When a document has active comments in markup view, page content scales to reserve the right markup area, anchor spans receive highlight + connector lines, and comment cards render author, text and replies without overlapping body text. Comment-free documents do not scale | Word 16.115 oracle PDFs in `convert_1000` (`with_comments_clean`, `with_comments_tracking`) | Synthetic in-code regressions comparing clean vs commented page frames, anchor connector geometry and non-overlapping stacked balloons |
| Tracked revision bars & inline/table markup | Insertions draw underlined in author color, deletions draw struck-through, deleted paragraph marks merge paragraphs in tracked view as Word does, and changed lines draw left-margin vertical change bars | Word 16.115 oracle PDFs in `convert_1000` (`tracking_without_comments`) and `docs/hld/08-rendering-spec.md`, "Word revision views" | Synthetic in-code regressions verifying change-bar coordinates, inline color/underline/strike and deleted-paragraph-mark line flow |

## Dependency readiness

- `Depends on`: `F-X413c` (pending, approved).
- Approved in topological order after `F-X413c` (`Q-S962-08` and `Q-S962-09` answered). Implementation waits for `F-X413c` completion.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | Synthetic commented document (single comment, multiple overlapping comments, threaded reply) in markup view | PDF renders scaled body, anchor highlights, connector lines and non-overlapping comment cards. comment-free document renders unscaled | `rdocx-layout`, `rdocx`, `rdocx-cli` | `comment_balloons_scale_page_and_draw_non_overlapping_cards` | `with_comments_clean` and `with_comments_tracking` scores jump from ~`42` toward `>= 78` |
| A2 | Synthetic tracked-changes document (insertions, deletions, deleted paragraph break, table row insert/delete, moveFrom/moveTo) | PDF draws left-margin change bars, per-author underline/strikethrough and Word-matching paragraph flow | `rdocx-layout`, `rdocx`, `rdocx-cli` | `tracked_changes_render_revision_bars_author_colors_and_merged_breaks` | `tracking_without_comments` improves from `56.41` toward `>= 78` |
| A3 | Full `convert_1000` (`1,000/1,000`) on release `rdocx-cli` | Overall `convert_1000` ITT mean exceeds `80.0` (beating `#1` `docx-editor` `79.43` and `#2` `jubarte` `78.35`), with any intentional Word baseline updates isolated and declared per `Q-S962-08` | `rdocx-cli`, `rdocx-layout` | Local synthetic regressions + stratified sample | Full `convert_1000` oracle run recorded, temporary outputs removed |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | `RevisionView::Accepted` vs `RevisionView::Original` vs `RevisionView::Tracked` on commented + tracked doc | Accepted hides deleted text and balloons (if configured). Tracked shows change bars, inline markup and balloons without colliding with headers/footers | Scaling clean or accepted-only pages when no markup margin is needed |
| C2 | Dense comments (5+ comments on one paragraph) | Balloons stack vertically without colliding and draw distinct connectors to each anchor | Drawing all balloons at identical `y` coordinates on top of each other |

## Rejected alternatives

- **Appending comments as footnotes at the bottom of the page**: rejected because Word's PDF oracle places comments in a right-hand markup margin, so footnote-style comments would tank pixel SSIM/Jaccard against Word.

## Test plan

**Test gate**: `golden` (from `docs/hld/14-development-backlog.md`).

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | golden / regression | `comment_balloons_scale_page_and_draw_non_overlapping_cards` (`crates/rdocx/tests/regression_test.rs`) | Comment-margin scaling, connectors and non-overlapping balloon geometry |
| local scoped | golden / regression | `tracked_changes_render_revision_bars_author_colors_and_merged_breaks` (`crates/rdocx/tests/regression_test.rs`) | Left-margin change bars, author colors and tracked paragraph flow |
| final sprint | oracle + harness | Full `neurotic_docx_bench` `convert_1000` scoring + `hash_harness.py --check` + `golden_png_harness.py --check` | Overall `convert_1000` ITT mean `> 80.0`, intentional deltas declared, temporary outputs removed |

## HLD impact

- `docs/hld/08-rendering-spec.md` (document Word-style comment-balloon margin scaling and tracked-changes revision bar presentation)
- `docs/hld/10-bindings-spec.md` (document CLI default / `--revision-view` contract per `Q-S962-09`)

## Risk routing

- **Layout, pagination, line breaking, text shaping** (`docs/hld/08-rendering-spec.md`): deterministic font mode for baselines. declare any intentional hash-harness delta explicitly.
- **An external oracle comparison** (`.claude/skills/differential-testing.md`): pin `neurotic_docx_bench` edition `2026-12` `convert_1000` oracle PDFs.

## Hash harness

Expected to keep clean-document baselines unchanged and declare any intentional delta on tracked/commented Word baselines in dedicated commits (`Q-S962-08`).

## Implementation checklist

- [x] Inspect Word oracle PDF geometry for `with_comments_clean`, `with_comments_tracking` and `tracking_without_comments` in `convert_1000`.
- [x] Implement Word-style comment margin scaling, anchor highlights, connectors and stacked comment balloons in `crates/rdocx-layout`.
- [x] Refine tracked-changes change bars, author colors, table revision visuals and deleted paragraph-break handling in `crates/rdocx-layout`.
- [x] Apply `Q-S962-09` CLI default revision-view decision in `crates/rdocx-cli`.
- [x] Add synthetic regressions, re-score `convert_1000`, delete temporary PDFs/PNGs, update HLDs, run `/microscope F-X413d --working` and `/verify --scoped F-X413d`.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-S962-08 | `F-X413c` A3, `F-X413d` A3 | Shared decision with `F-X413c`: authorize deliberate, visually verified re-recording of affected Word hash-harness/golden baselines in isolated commits when Word-compatibility layout or markup rendering improves fidelity (Recommended). | Answered 2026-12-11 by user: Recommended (shared with `F-X413c`). |
| Q-S962-09 | `F-X413d` A1 to A3 | Keep `rdocx-cli convert` default `--revision-view accepted` (preserving existing CLI compatibility while the `rdocx-*-markup` lane passes `--revision-view tracked`, matching `docxide-pdf --markup`) (Recommended for backwards compatibility) vs changing `rdocx-cli convert` default to `tracked` so even the unflagged `rdocx` lane matches Word's Save-as-PDF default. | Answered 2026-12-11 by user: Recommended (keep `rdocx-cli convert` default `--revision-view accepted`, using `--revision-view tracked` for the markup lane). |
