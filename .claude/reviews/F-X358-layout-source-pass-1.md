# F-X358 ordinary recursive layout source pass 1

Disposition: changes required within the selected structural prototype. D: 1. S: 0. N: 0. This is an independent source and retained-check assessment. I authored neither the implementation nor its evidence and executed no candidate, compiler or test.

## Defect

### D1, P2: inherited hidden state prevents a nested child's explicit false from being resolved

At `/private/tmp/s961-f358-ordinary-source1/crates/rdocx-layout/src/engine.rs:18354`, the iterative line frame skips the entire containing run when its effective `vanish` is true. It therefore never reaches the nested Ruby dispatch at `engine.rs:18363`. For a complete explicit outer Ruby whose base run contains an inner Ruby, set that containing run's `vanish=Some(true)` and the inner base run's `vanish=Some(false)`. The inner base's direct false should override the inherited true under the selected outer-before-child contract, but the inner owner is never measured. If this is the only outer base content, the empty-base branch at `engine.rs:18327` removes the whole result. The same early skip affects nested owners inside rt. At the top-level natural-owner caller, the ordinary hidden-run skip at `engine.rs:13205` similarly precedes the new dispatch at `engine.rs:13377`.

The shared resolver itself correctly applies the actual child's direct properties last at `/private/tmp/s961-f358-ordinary-source1/crates/rdocx-layout/src/style_resolver.rs:593`. The traversal prevents that correct precedence from taking effect. The selected requirement explicitly includes child false overrides in `.claude/scratch/F-X358-ordinary-native-prep-20261120/RECURSIVE-EXPLICIT-LAYOUT-v2.md:40`, adopted in `.claude/plans/F-X358-design.md:687`. Separate suppression of hidden scalar leaves from traversal of actual nested owners, carrying the effective containing properties to their children. Add a complete explicit nested visibility discriminator in both base and rt, plus the natural outer-owner case. Existing prepared false controls exercise bold/italic, so they do not detect this visibility failure.

## Bounded source credit

The bottom-up work frontier uses current borrowed model children without reading baseline/source facts. Literal slices stop before each nested Ruby and resume afterward. Atomic groups retain intrinsic size and use baseline-relative translations. Composition preserves historical `max(Ab,r+At)` and `baseline+Db`, including the E1 advance9 versus metric-containing13 conflict. Distribution counts an actual nested group as one unit while leaving its children intact. The no-group path retains the former glyph-count arithmetic and mutation order. These observations follow the complete engine delta, particularly `engine.rs:18252`, `engine.rs:18294` and `engine.rs:18315` in the frozen private tree.

The substantive shared style extraction preserves the ordinary resolver's assembly and supplies outer-before-child character/direct precedence without duplicating style-chain lookup. Current Ruby fingerprints traverse properties and both current lines. Base-only character starts exclude rt, Ruby painting retains `source=None`, and physical inventory enters current rt before base without inventing Field owners. The old source whitelist still declines natural Ruby. The retained-key estimator conservatively saturates to `usize::MAX`, rather than silently undercounting the COW payload. No new source authority, default completion, signed formula, metric-containing box or Field lifecycle policy appears in the reviewed delta.

The eight proposed tests have meaningful source assertions for N1-N4, atomic D1/D2, exact pure-glyph vectors, E1, base-only S1 offsets, current annotation invalidation, held-clone/COW-history behavior, physical Field order and shared style precedence. Synthetic metrics exercise production assembly and composition. They establish no runtime result, outline bound or painted-ink containment.

## Custody and actual evidence

Direct byte hashing verified all 36 LAYOUT-MANIFEST entries and all 5567 CHECK1-INPUTS entries against the frozen private source. Both individual diff files reproduce the complete before-to-after images exactly. Live, after and check1-source copies agree at engine SHA256 `03cf6a727e0ba1081b481aaa2b012c437da177148e01eb396e271f76f10c6727` and style resolver SHA256 `1f5a2fa753c1c8116f002ab9087e24a346d125c9e679cb8ad4da3260e8029d23`.

The actual retained command is one locked/offline, no-default-features library check. CHECK1-TOOL.json records terminal exit0. The raw stream ends in successful dev-profile completion at `.claude/scratch/F-X358-ordinary-layout-20261120/check1.stderr:119`, with the five existing lower-library warning groups at line117 and no engine/style diagnostics. No tests were compiled, discovered or run. Preserved preparation duplicate-helper generations and the corrected 12-versus-13 metadata assertion remain setup feedback, not semantic RED.

Full B1-B4, Native migration and source remaps, imported/comparator/resource qualification, defaults and signed/extent decisions, actual Field lifecycle, the explicit-positive compatibility gates and final integrated acceptance remain pending. Those acknowledged obligations are not additional defects in this bounded source pass. This report grants neither whole-feature approval nor layout semantic GREEN.
