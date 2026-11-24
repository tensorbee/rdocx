# F-X359 target-free prepared source review, pass 1

## Verdict and boundary

0 defects, 0 smells, 0 nitpicks in the prepared tests and proposed target-free guard. This is a source-only review. Prepared RED has no compiler, discovery or runtime outcome, and the production guard is not applied. No semantic RED/GREEN, execution authorization, design approval or whole-feature acceptance follows this report.

Read PREPARED.md first, then BEFORE/RED, the complete test delta, common test block, proposed production patch and actual caller, validation, repair, insertion and relocation context. The reviewer authored neither source nor evidence. F358 private source was not accessed.

## Guard assessment

The proposed condition at `.claude/scratch/F-X359-ordinary-targetfree-20261120/planned-red-to-green.patch:7` asks whether any discovered source needs a bookmark. When true, it retains the existing full operation-local index path. This includes mixed target-required/target-free source sets. When false, it supplies empty retained-selection and endpoint maps without constructing candidate geometry.

Required capture/preparation, dynamic span parsing, semantic projection, bookmark validation, deterministic layout, source discovery, style handling and crossing-repair calculation remain before that proposed boundary. In particular, the actual `TocRebuildInput::project` still calls inspect_toc_bookmarks, whose duplicate, missing/unmatched, reversed and physical-offset checks remain at `/private/tmp/s961-f359-ordinary-source1/crates/rdocx/src/field.rs:12015`. The guard bypasses candidate-index work, not these original validators.

The allocation loop skips every source when all needs_bookmark values are false, leaving bookmark_by_paragraph empty. Actual insertion at the same `field.rs:14504` skips paragraphs without a requested inserted target before consulting geometry. Empty endpoint maps therefore hide no requested target bounds or missing-paragraph error.

Crossing repair remains independent of candidate maps. Repair discovery at `field.rs:12121` uses captured ranges and supported TOC spans. Repair ends at `field.rs:14544` use all_toc_spans. end_boundary_bookmark_starts at `field.rs:14894` emits repair starts before its distinct generated-target branch. Existing dynamic replacement and relocation at `field.rs:15831` retain those markers and their checked placement. Neither repair direction is conditioned on fragment-index creation. No new Source/model authority, public API or persistent geometry is introduced.

## Desired test assessment

The common helper in retained RED `field.rs:26905` executes public rebuild and checks report1/0, empty diagnostics, exact target-free TOC1 signature, old-cache removal, one matched marker pair with expected id/name/text and issue-free public bookmarks before requiring zero preferred-ID requests, candidate-pair visits and endpoint visits. The work metrics are the existing observations of actual traversal sites. A no-op implementation or a target-producing rebuild cannot satisfy the semantic premises merely by returning zero counters.

The existing direct case retains its real name-suffix controls and adds the stronger zero-work requirements. The new accepted-wrapper repair case at retained RED `field.rs:26947` supplies a start consumed with cached result and a surviving end after the field marker. It checks matched originalTarget preservation before the work assertions, then requires the external reference, accepted wrapper author, live/reopened behavior and identical saved main XML. Its structure is a bounded mirror of the existing target-free repair fixture, not a new helper-only replacement policy.

The first failing work assertion can prevent subsequent assertions and repeat stages on RED. That is an honest expected execution boundary, not evidence that those later checks already ran. Actual compilation, positive discovery, reached semantic premises, desired-work failure and later fixed results remain required before runtime credit. The prepared tests do not establish performance or resource bounds beyond their named candidate/endpoint observations.

## Source custody and counts

Fresh hashing confirms BEFORE Field `8c06562a4dd9419d99d75957b1e2123c38723c770d56daf7d9eca2ac9d41e346` and RED Field `e5bd5224e0cd979b3b1fd42d40275d9c15046b228070df1f517bc2b8751a74dc`. The live F359 Field matches RED. Recomputed before-to-red.patch is complete and exact. The retained common test block occurs byte-exactly in RED. The delta changes test code only, leaving production guard application for a separate phase.

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

Only read-only source, diff and hash inspection plus this report write occurred. No candidate execution, compiler, tests, old helpers, process probes, remote calls, Git mutation, source/plan/shared-record edit or F358 private-tree access occurred. Full B1-B3, P1-P10, mutants, scoped/formal/final gates remain pending. Review ends here.
