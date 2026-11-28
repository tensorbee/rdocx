# F-X357 pre-B1 unit-refusal fixture, pass 2

**Reviewed:** Only the Q1269 fixture correction in worker357 `.claude/scratch/F-X357-Q1268-Q1269-fixed1-20261128`. Manifest `a36addf5584ab7d8c489d6571ea7856125bce6feb32dfe23b4f6963b27bc5bb4`, all ten members authenticated. Frozen styles after-image `9f15966c8a17ac0640560e40a5c8437290b8562ea594c1e69db82d1011c2caad`. Source citations below refer to this immutable `styles.rs.after`.

**Verdict:** 0 defects, 0 smells, 0 nitpicks. The Q1269 source-premise correction is supported. Runtime qualification remains pending.

## Actual emitted and fallible input

The three first/middle/last bad-owner schedules now insert a complete qualified `uiPriority` child with `not-u32` at rank 254 (`styles.rs.after:15857`). This is below the final exclusive rank-255 drain, unlike the old omitted input. The test requires the exact child bytes inside the actual bad unit at line 15867 and retains the original real modeled publication-root premise at line 15864. It prepares the actual publication-root context at line 15876, then calls both the ordinary Style reader and actual observed unit reader before any refusal expectation. Both Results must be the exact existing `InvalidValue` priority error, and the observation must have no pending metadata failure at line 15888.

These premises use the existing fallible scalar decoder, not a new XML-validity policy. The ordinary helper at line 15836 derives the actual qualified Style prefixes and complete lexical bindings from that prepared context and invokes the existing reader. It does not pretend that a raw unclosed element necessarily causes a semantic refusal. The expected error agrees with the existing `parse_style_priority` implementation at line 7979.

The four direct Style/default first-or-late schedules now use complete namespace-qualified size leaves under actual `rPr`, and under `rPrDefault` for defaults (`styles.rs.after:15941`). Each case prepares the real styles-root context, independently invokes both ordinary and observed existing readers, and requires `InvalidValue` containing both the actual size element and `not-number` at line 15982. It also excludes a pending metadata failure. The existing measurement decoder returns that error through fallible integer parsing, rather than accepting invalid input through a default. `crates/rdocx-oxml/src/properties.rs:656` defines the actual `InvalidValue` message and rejects nondigit measurement bytes at line 679. No new decoder or reader is introduced.

## Refusal, recovery and applicability

The three published-unit schedules retain independent expected flags with exactly the chosen owner false, every unit attempted, no qualified root belonging to the failed owner, and retry failure without changing any qualification flags (`styles.rs.after:15898`). Thus the correction preserves both later-sibling processing and monotonic no-resurrection behavior.

The four direct schedules retain actual first-versus-selected read counts `(1, late)`, semantic refusal as false rather than pending error, and a genuine fresh good sibling read using the same left context. The sibling must qualify and increase the left read count to two (`styles.rs.after:16024`). The final assertions still require all three bad positions and all four direct schedules before the seven-case completion record at line 16062. These are authored assertions, not earned runtime counts.

Independent byte comparison confirmed that the API component and all bytes outside this one unit-fixture test are exact to the separately reviewed API-fix after-image. Therefore the ended Q1268 assessment `06c8f928` remains applicable. Native28 tests, public56 and writer8 controls were not changed. The ended Q1269 finding `e14983b3` and actual failed Native29 epoch remain preserved.

No compiler or body was run in this review. The packet is uncompiled and the seven corrected schedules still require actual qualification. This pass does not establish B1 omission, full feature readiness, mutation sensitivity, scoped or final gates. Only this report was written.

END. Review-only lease released.
