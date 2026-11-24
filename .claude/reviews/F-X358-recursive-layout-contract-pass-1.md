# F-X358 recursive explicit layout contract review, pass 1

## Verdict and disposition

1 defect, 0 smells, 0 nitpicks. The recursive group mechanism and stated arithmetic are suitable draft directions, subject to the correction below and explicit integrator scope selection. No implementation, compiler/test execution, API or geometry contract is approved by this review.

The author correctly stopped partial Native preparation at a substantive nested-layout boundary. The shared style-resolver work, legacy explicit advance-box decision and source-attribution decision remain real coupled obligations. Their acknowledged unperformed implementation is not a finding. Full B1-B4 and final acceptance remain open.

This reviewer authored neither the proposal nor the source. Read CHECKPOINT.md and RECURSIVE-EXPLICIT-LAYOUT.md first, then the sole F358 draft and actual annotation measurement/distribution, style resolver, group layout, transform and source-coordinate definitions.

## D1, P2: font metric envelopes do not establish actual painted ink bounds

Citation: `.claude/scratch/F-X358-ordinary-native-prep-20261120/RECURSIVE-EXPLICIT-LAYOUT.md:50`, `:52`, `:54` and `:93`.

The proposal correctly distinguishes a historical advance box from a larger containing interval, but then identifies `[-Ab,Db]` and `[-r-At,-r+Dt]` as actual painted bounds and states that E1's painted rt reaches y13. The existing A/D inputs do not establish that fact. `measure_annotation_line` obtains them from font-wide metrics at `crates/rdocx-layout/src/engine.rs:18119` and takes their maxima at `:18125`. `FontManager::metrics` at `crates/oxml-layout/src/font.rs:3209` scales the face ascender and descender. Those values are not the outline bounds of the selected shaped glyphs. A particular glyph sequence can paint a smaller or different interval, and glyph overhangs are not proved bounded by this calculation.

E1's arithmetic remains valid as a metric-envelope discriminator: base A8/D1 and rt A3/D5 at r0 give historical baseline8/height9, while the translated rt descent metric reaches y13 and the proposed metric-containing formula gives height13. No actual painted descent13 follows without an independently established leaf ink extent. The same distinction applies when recursively unioning child bounds. Translating font metric envelopes is not measuring actual leaf ink.

Correct the proposal's terminology and oracle before selecting implementation scope. Describe these A/D intervals and E1 as metric envelopes, with the exact advance9 versus metric-containing13 incompatibility retained. If actual painted-ink containment is a required separate observation, name a concrete glyph-outline or rendered-bound measurement and fixture with independently known ink bounds. Keep that evidence pending until performed. Do not use font ascent/descent counters as proof of the new painted-ink claim, and do not weaken the existing explicit-vector compatibility gate.

## Architecture and numeric assessment

Existing InlineItem::Group metrics at `crates/oxml-layout/src/line.rs:2170`, GroupElement at `crates/oxml-layout/src/output.rs:498` and transform composition at `crates/oxml-layout/src/transform.rs:38` support the proposed child-local placement without new public fields. A child baseline B translated by parent baseline y minus B places its baseline at y. Using height as ascent or scaling the child by the enclosing font-size ratio would change that result.

N1-N3 are arithmetically consistent with the stated historical metric formulas. N2 gives outer baseline10/height12, inner origin(5,2), inner baselines10/6 and outer rt baseline4. N3 gives outer baseline13/height15, inner origin(2,0) and inner baselines8/4. These are unexecuted composer expectations, not measured font results.

The nearest explicit-size boundary is a substantive proposed policy, clearly identified as such. It preserves each child's explicit base/rt sizes and local raise while allowing enclosing literal siblings to use their enclosing override. Missing/legacy policy is explicitly not inferred from these complete-property fixtures.

D1's four-unit DistributeLetter arithmetic gives gap4 and origins0/6/13/27. D2 gives gap2.4 and origins2.4/6.8/12.2/24.6 with the final trailing2.4. Treating a nested group as one unit preserves its internal alignment. Retaining the original pure-glyph distribution path is an appropriate compatibility discriminator, including Other and zero/one glyph behavior. It must still be proved by actual unchanged vectors, not this algebra.

The style-resolver coupling is accurately identified. The actual resolver at `crates/rdocx-layout/src/style_resolver.rs:573` assembles defaults/table/paragraph before character styles, with private character-style lookup/chain helpers. Merging two fully resolved results can overwrite an outer explicit value with a child's inherited default. The shared refactor needs separately selected source scope and actual outer/base/rt precedence controls, including explicit false. Preserve the sole draft's `F-X358-design.md:126` requirement that annotation receives the outer context while keeping its own run properties and source owner. It must not borrow the base's final merged properties.

The source-coordinate proposal correctly separates accepted base-only offsets from physical rubyPr/rt/base ownership. S1's LBCDR and its five scalar intervals are consistent. Annotations x/y consume no accepted interval. Existing SourceSpan at `crates/oxml-layout/src/output.rs:110` cannot be replaced with a RubyPosition or byte range. The proposal also correctly treats changing old all-None Ruby glyph attribution as a separate observable decision. Geometry or string equality supplies no source identity or inverse-edit proof.

## Evidence and pending boundary

Fresh hashing reproduces proposal digest `f91b0651c252a9928388e85c3169e3a5e33bf8651da33bb8b73b6004e15ed13a`. All55frozen preparation manifest entries match. The sole plan and all five supporting source hashes match the proposal's pins. No geometry, shaping, render or runtime result was produced in this review.

Preserving historical nonnested advance boxes while retaining recursive positioned children is a coherent bounded structural direction. It does not simultaneously resolve the larger metric-envelope contract, actual ink containment, shared style assembly or direct source attribution. Selecting compatible synthetic nested fixtures can qualify the mechanism only. It cannot narrow admitted inputs, introduce fallback/refusal or close those explicit compatibility obligations.

## Counts and handback

- Defects: 1.
- Smells: 0.
- Nitpicks: 0.

Only read-only document/source/hash inspection plus this report write occurred. No implementation, candidate/compiler/tests, old helper execution, process probes, Git mutation, remote action or source/plan/shared-record change occurred. Review ends here without remediation or execution authorization.
