# F-X395 design contract pass 2

## Verdict and disposition

0 defects, 0 smells, 0 nitpicks. Pass 1 D1 is closed at the design-contract level by revision2. Recommend approval of this bounded contract. Implementation remains blocked until the actual F337 and F349 provider requirements and the sprint's all-design barrier are satisfied. This report does not claim a repaired product or passing F395 test.

Read the full current sole plan, independently confirmed SHA-256 a8e7a902dc1d3aca883d5b5dae6eb2d87d6367b92855db99f24e8f71c7054175, the retained draft1 and revision diff, pass1, relevant current projection/layout/EPUB sources and HLD08/HLD10 guidance. The final current plan explicitly records the integrator's dependency reconciliation. The earlier retained revision diff preserves its prior pending-reconciliation wording and is not treated as the final plan text.

## D1 closure and compatibility

The branch inventory correctly separates default and boundary modes, direct already-expanded fields/wrappers, SDT Field carriers, revision paragraphs and descendant control paragraphs. It names the intentional recovery of previously omitted default-mode wrapper content. Existing source confirms the direct SDT Field carrier behavior in both collectors and the different default-mode revision/control path. The revised contract no longer promises unchanged projected run shapes. See .claude/plans/F-X395-design.md:58 through :73, and crates/rdocx-oxml/src/text.rs:18097, :18299, :18583 and :18602.

The contract preserves physical source and handle selection separately from flattened link coordinates. The ASCII P/!/x/Z fixture states the expected mode-specific shapes and a concrete logical suffix interval while requiring independent source-owner assertions. Formatting coverage includes inherited carrier properties, explicit false overrides and a separate code-style leg. A drawing leg requires actual resolved order and geometry, followed by special/literal and distinguishable computed/current-value legs. These discriminate the compatibility risks identified in pass1 without requiring historical modes to share an internal vector. See .claude/plans/F-X395-design.md:75, :77 and :83 through :87.

Joined layout is now an affected consumer with mandatory deterministic semantic and positioned-coordinate evidence. This matches the existing accepted-view prefix use, field-aware private projection and Field-dependent preparation/computation. A bounded existing engine.rs caller repair is permitted only for a demonstrated integration effect. The contract forbids reconstructing Fields from labels or compensating through ordinary Special offsets, and requires revised design if existing private mechanisms cannot preserve the source role. That is a concrete implementation boundary, not permission to waive A9. See .claude/plans/F-X395-design.md:79 and :81, crates/rdocx-layout/src/engine.rs:5289, :2442, :12894 and :12942, and docs/hld/08-rendering-spec.md:1154 and :2129.

## Whole-contract assessment

The original registry-based link/run/boundary append mechanism, enclosing-link precedence, both projection modes, accepted owner order and source-preservation requirements remain intact. EPUB inventory still must consume the same accepted links as its render projection. Ordinary URL restrictions, scalar/current authority and physical hyperlink editing exclusions remain separate. The new branch obligations do not weaken A1-A8 or the original 4642 composition and exact character controls. See .claude/plans/F-X395-design.md:35, :50, :89, :91 and :139 through :149, crates/rdocx/src/epub.rs:1901 and :2519, and docs/hld/10-bindings-spec.md:1924.

A9, C10/C11, local layout evidence, meaningful authority/formatting mutants, HLD08/HLD10 impact and final layout risk routing all carry the expanded compatibility work. The contract uses existing private source/layout mechanisms and existing public import/export/cache operations. No new public owner model or API is silently authorized. No unresolved product choice or additional design omission was found. See .claude/plans/F-X395-design.md:147, :164, :165, :185, :198, :199, :206 and :231.

F349 is an explicit formal dependency in the current plan and shared HLD14 story. Its design approval and isolated prototype are explicitly insufficient. Actual completed gate or an approved and passed genuine LOCAL provider checkpoint, reviewed integrated ancestry and refreshed source pins are required before implementation. See .claude/plans/F-X395-design.md:6 and :131, and docs/hld/14-development-backlog.md:12222.

## Counts and pending evidence

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

Actual F395 Base/fixed shape observations, RED/GREEN, semantic and layout controls, relationship-backed EPUB/HTML/Markdown, current-state/save-reopen/source witnesses, mutants, scoped verification, independent implementation microscope and final integrated riders remain pending. Their absence is not represented as a passing test or an artificial design finding. Pass1 remains the unchanged historical nonzero review.

No candidate code, build, test or Git operation was executed. No product source or plan was edited. Held worktrees were not accessed. Only this report was written, and the review ended without remediation.
