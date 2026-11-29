# F-X406, Product1 production source, pass 1

**Reviewed**: The frozen first production checkpoint in `.claude/scratch/F-X406-product1-20261129`, two source diffs with137 added and10 removed lines. Approved plan SHA-256 `64ae4fdf932d25fce201dc90aa8dfa68d07b75654a956c8e30df05d9f7d58814`.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Independence and evidence boundary

The production author is a different agent. I authored the original OLD test carrier. This review assesses only the new production implementation and its passive observations, not the adequacy or approval of my test design. Full test review, HLD completion and working microscope remain separate.

The manifest SHA-256 is `f1780e0f48908b4ab798022815f6363c4d8d1f442e24bc2a6e3a0b8b1817eec2`. All29 member sizes/hashes authenticate. Both forward diffs reconstruct exactly from the frozen beforeimages and afterimages. Actual afterimage hashes are `d48ba5e0f431b896741374a2a6a41823b8018498ea279b21401c299e1961fc6a` for comparison and `ff21e5d2e6426733cc6a96b9f0475979d02d7298f7afb4e0501dafc739496906` for revision. No live worker files or private donor members were read.

## Defects

### D1, repeated pair-candidate visits are absent from the work observations

`.claude/scratch/F-X406-product1-20261129/revision.rs.after:2542` scans `pairs` for every attempted reference, including continuing the iterator to exclude a second match. None of those predicate evaluations increments a work observation. The new fields at `:309` and diagnostics at `:363` observe extractor calls, element visits, revision copies and metadata string bytes, but not pair-candidate visits. Existing provider counters at `:1726` onward measure qualification and its source traversal, not this subsequent repeated search over a cached inventory.

The missing term matters for multiple pairs and multiple otherwise eligible owners in the same part. The inventory is qualified once, while each extractor invocation can inspect the cached candidates again. An implementation can therefore increase that pair-search work without changing the observed extractor node/copy counts. This leaves the explicit actual element/pair/metadata visit requirement in `.claude/plans/F-X406-design.md:195` incomplete. It is an observation-contract defect, not evidence of a semantic resolution failure or exceeded resource limit.

Add a passive counter at the actual candidate predicate evaluation in the existing observer, expose it with the existing numeric-only observations, and bind zero/many and cached repeated-owner controls to the actual visited candidates. Preserve early termination, the current proof semantics, existing getter compatibility and release behavior. Do not substitute inventory length or call count for visits, add a new quota or credit unexecuted measurements.

## Smells

None found.

## Nitpicks

None found.

## Production aspects without additional findings

The caller preserves each actual part's borrowed tree and stores its optional pair inventory beside that tree. The unchanged ordinary helper is called first with its exact reference range and direction. Its Err propagates, its Some is retained, and only its None plus a completely selected nonempty closed definition permits new qualification. The real current-scope qualifier uses Accept orientation and `get_or_insert_with`, including retaining an empty inventory. Marked owners, reference cardinality and complete qualified census checks precede that branch. See `.claude/scratch/F-X406-product1-20261129/comparison.rs.after:5768`, `:5802`, `:5811` and `:5834`.

The extractor binds the exact qualified reference span to its actual modeled run, direct directional move wrapper and containing paragraph. It chooses exactly one pair by the physical Accept-oriented source or destination paragraph, independent of the outer action. It then retains every actual revision occurrence and its range/metadata from both paragraphs, sorted by physical paragraph order, and requires equality with the provider's complete occurrence count. It does not deduplicate by revision ID, author or timestamp. See `.claude/scratch/F-X406-product1-20261129/revision.rs.after:2495`, `:2516`, `:2538` and `:2553`. The unchanged provider has already checked shell/container/endpoint/current selection and every actual paragraph revision at `:1976`, `:2218` and `:2323`.

The new crate-visible type retains private fields and has the existing sole provider initializer. The new production caller uses inventory and extractor from the same local immutable tree. No new parser, public API, Source origin or authority is introduced. The exact source diff preserves both old renderer acquisition calls and the old ordinary helper body.

Returned proof occurrences enter the existing selected conjunction at `.claude/scratch/F-X406-product1-20261129/comparison.rs.after:5864`. The existing common removal verifies the original current note part, Arc, owner span and reference cardinality at `:5923`, then uses its existing checked counts, disjoint batch and publication-root transport. Its implementation is unchanged. Discovery remains a deferred Result before authoritative main rendering, with consumption afterward at `.claude/scratch/F-X406-product1-20261129/revision.rs.after:710` and `:778`. This change adds no earlier public error catch, partial commit or leaf-guard waiver.

Actual extraction node visits and metadata copies are recorded at their new source sites. The metadata-copy counter also corresponds to copied occurrence ranges. These observations are genuine partial accounting, subject to D1, and are not proof that measurements or assertions have run.

## Pending and excluded

No Cargo, Native or other runtime was executed in this review. The packet's pinned rustfmt/diff checks are source checks only. Root's intermediate all-targets check was pending when assigned and is not consumed as semantic evidence here. No FIXED success is assumed for either donor branch or the legal publication controls. Original OLD admission and cause classification remain separate evidence.

All actual FIXED/lifecycle/work controls, meaningful sensitivities and exact restoration, five HLD changes, scoped verification, independent full working microscope, integrated genuine LOCAL and installed/final riders remain due. This pass ends with the single cited observation finding and no source remediation.
