# F-X395, unavailable qualification, pass 2

**Reviewed**: Only Q937's existing error-control test replacement and its ended one-body qualification, against production qualification pass1 D2.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. D2 is closed for this identified unavailable-reader control. Wrapper-context finding Q936 remains separate and blocked.

## Source and actual qualification

Read each HANDOVER first and authenticated all eight ordinary source members under active F395 `.claude/scratch/F-X395-Q937-source1-20261125`, manifest SHA256 `3f128431ca098d57ff858be8245afdcd6044b13e90ac465f35975d60e27066e6`, and all15 ordinary runtime members under `F-X395-Q937-run1-20261125`, manifest `00c1704b3e0a4a65610527a8ee8e420026638ed460e0aaa3eacd765cdcacda68`.

Independently proved that replacing only the old test body with the frozen new body transforms the complete prior lower source `2b5871e2` into `c6cc6942f263db1bd75f0a35335f995530e26965b263d32f19dfbfc30d11f747`, with an exact whole-file inverse. Only the existing XML literal and its expected-error explanation change. No parser, revision reader, projection helper, Source flag or wrapper-storage policy changes. The other six source pins remain identical throughout the actual build, catalogue and body result records.

The new literal is ordinary deferred revision XML containing a simple PAGE Field whose cached run has qualified `w:sz w:val="q"`. Initial `CT_Revision::from_raw` must actually succeed. The selected clone's actual `physical_content_paragraph_mut` must then return an Err, before the fallback observations. Both prerequisites are now reached. Raw BODY.stderr records `InvalidValue` with `w:sz/@w:val "q" is not an integer measurement`. It is a real typed reader error, not an injected failure or an assumed unknown-entity rule.

After observing that same source's materialization error, the test places the original unmodified revision between physical P and Z. Both infallible projection modes must return PZ with no hyperlinks, while the original model, serialized source and actual accepted physical paths remain equal to their before values. Actual BODY.stdout completes the body successfully. The test does not replace the original revision with its materialized clone or force a source/current flag.

Fresh lower LIB exit0, exact positive catalogue1 and body exit0 are separately recorded and agree with their raw streams. No other test was run in this batch, and no current-state or exporter result is inferred from this one-body success. Artifact JSON is an inert current-build descriptor, with no copied executable queried or run by this reviewer.

## Preserved limits

The original unknown-entity fixture remains a failed prerequisite with zero unavailable-fallback credit. Its observed literal text is not relabeled as an Err, and no entity/parser policy was changed to satisfy the test. The correction qualifies only the existing accepted-reader refusal fallback of the current projection candidate.

Already-materialized current-cache behavior, the six Q936 wrapper-context metadata failures, the unrun fixed current/exporter stages and the rest of A1-A9 remain due. This pass supplies no wrapper namespace repair, storage selection, layout evidence, all-GREEN claim, mutation result, microscope/scoped completion or final integrated acceptance.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

Only this canonical review file was written. No product, plan, status, compiler, runtime, helper, controller, executable or retired/held tree was accessed. Return to INT. This affected review is ended.
