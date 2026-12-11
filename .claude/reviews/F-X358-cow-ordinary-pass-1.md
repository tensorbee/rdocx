# F-X358 bounded ordinary COW review, pass 1

## Verdict

1 defect, 0 smells, 0 nitpicks in this bounded milestone. The COW construction and retained two-body evidence support their stated local claims. The changed checked-disposal path has one concrete regression. This is an independent source and retained-evidence review by an agent that authored neither the implementation nor its evidence.

This report does not approve the draft design, public APIs, defaults, geometry, Source behavior or F345 provider completion. Full B1-B4, raw replay, imported legacy-domain qualification, Native lifecycle work and Source resource qualification remain unperformed. Their absence is not counted as a defect in this partial milestone. The five unused-code warnings are acknowledged staging feedback.

## D1, P2: Ruby ownership bypasses the existing iterative checked disposal

Citation: `.claude/scratch/F-X358-ordinary-prototype-20261120/after/crates/rdocx-oxml/src/text.rs:1849` and `:1855`. These are the authenticated final private source bytes, also present at `/private/tmp/s961-f358-ordinary-source1/crates/rdocx-oxml/src/text.rs:1849`.

The beforeimage explicitly moved each legacy Ruby annotation run onto the `CheckedDiscard` frontier. The final implementation replaces that traversal with `drop(paragraph.rubies)`. The Run arm also has no `RunContent::Ruby` case, so a natural run-owned Ruby reaches the wildcard and is dropped normally. Both routes recursively destroy a final uniquely owned RubyState and its CT_R, Field, Drawing and nested Ruby descendants instead of using the existing iterative disposal machinery.

This changes existing cleanup behavior, rather than merely leaving a future acceptance row untested. A concrete discriminator is the existing deep owned Field chain placed in a Ruby annotation run, followed by checked paragraph disposal. The previous annotation traversal queued that run and iteratively released its Field descendants. The final direct drop recursively releases them. The same bypass applies to owned natural Ruby base or annotation runs. A sufficiently deep tree can therefore exhaust the thread stack during candidate retirement or replacement. Shared Arc handles can defer this until their final release, they do not eliminate it.

The existing disposal contract and its deep owned-slot/concurrent-source controls are visible at the same retained `text.rs:1820`, `:40982` and `:41072`. A production caller explicitly installs a replacement and sends the displaced paragraph through this iterative disposer at `/private/tmp/s961-f358-ordinary-source1/crates/rdocx-oxml/src/placeholder.rs:360`. No runtime overflow or new regression execution is claimed in this review.

Preserve the iterative frontier when releasing current Ruby state and any final private baseline owner, while respecting shared Arc ownership. The two COW tests do not exercise this cleanup path. This finding does not assert that raw replay or the wider Source resource campaign has been qualified.

## Source assessment

Read the checkpoint first, then AGENTS.md, CLAUDE.md, WORKFLOW, the current draft contract and contract pass 2. Reviewed all three complete canonical-before to final diffs, their retained before/final snapshots, the successful compile snapshots, the syntax migration diffs and affected parser, writer, equality, owner-walk and clone-correspondence contexts.

Natural Run parsing moves the original capture allocation into a private fact on typed success and returns that owned allocation on raw fallback. The base vector moves into current state before the same state Arc is shared with the baseline. Mutable accessors use Arc::make_mut. Clone shares the current state and source fact. No additional parse is introduced solely to construct the baseline.

The new writer publishes current owned base and annotation runs. Source matching remains inert in publication. Its Field comparison distinguishes immutable source identity from public semantic equality and conservatively declines some unsupported comparisons. This partial comparator is not treated as a complete replay authority.

The modified ordinary resource and model-reference walks visit current base and annotation runs. Clone correspondence pairs current Ruby raw/property fragments and reaches current child runs through resource_children. Current membership registers current text and raw leaves. None of those changes enumerates fact.baseline or captured fact.raw as another physical owner. The F367 change adds current Ruby descendants to its existing frontier while retaining memoization, reservation fallback, observations and Field rejection. No separate defect was found in these bounded walk changes.

The lower test migrations preserve their assertions and fixture values while replacing removed direct fields and struct literals with accessors. They establish compilation, not a claim that migrated legacy paragraph tests passed.

## Evidence authentication

Fresh read-only hashing matched every EVIDENCE-MANIFEST entry. Recomputed complete unified diffs exactly matched all three final.diff files. Live private source, retained final snapshots and successful compile snapshots have identical hashes for all three modified files. Independently comparing all 5567 recorded tracked inputs found exactly ruby.rs, text.rs and document.rs changed, with 5564 unchanged.

The actual raw check log reports success and five warnings. The first test compile ends with build-finished success false and 15 setup/type errors. The second ends with success true and no compiler errors. Its selected compiler-artifact row exactly matches SELECTED-ARTIFACT.json, including the private source manifest, dedicated target and optimized test profile.

The original selected artifact and retained executable both hash to `3dffa51b3f1a569ee429876e99157529fc0b494f2694525a1a10a655948e5da7`. Discovery contains 1354 actual test entries and both exact COW names. The retained raw body logs each report one passed, zero failed and zero ignored, with 1353 filtered out. Discovery is not a whole-suite pass. Compile1 is not semantic RED. These observations prove neither complete comparator coverage nor Source, Native, geometry or full-feature acceptance.

## Counts and handback

- Defects: 1.
- Smells: 0.
- Nitpicks: 0.

Only read-only source, log and hash inspection plus this report write occurred. No candidate executable, compiler, tests, old authored tools, process probes, remote calls, Git mutation or held-worktree access occurred. No source, plan or shared metadata changed. Review ends here without remediation.
