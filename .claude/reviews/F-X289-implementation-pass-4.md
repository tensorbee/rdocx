# F-X289, implementation, pass 4

**Reviewed**: an affected pass, limited to S2. The delta is `/private/tmp/s961-f289-overlay-fix-1/HLD04_S2.diff`. It replaces three lines of `docs/hld/04-opc-and-packaging.md` (2213 to 2215) with four (2213 to 2216).

The pre-edit copy `hld04.before-s2.md` has sha256 c5f8ef1d...e319d, which is the pass 3 HLD 04 hash. The worker file is now 5b3b532f7e0845e8670b104fff6149dfaf1b23993802b2460e715b04d3401625, at 41/3. Its diff against the pre-edit copy is exactly the declared delta.

Every other dirty file is byte-identical to pass 3. That covers field.rs 3e990047, document.rs 9df7fed9, test_core.py faee3736, and HLD 03, 08, 10, 12 and 14. HEAD is still 03384b05.

**Reviewer**: claude independent microscope subagent

**Verdict**: 0 defects, 0 smells, 2 nitpicks. This is the whole-implementation verdict, carrying pass 3 forward.

## Defects

None.

## Smells

### S1, closed in pass 2, still closed
`crates/rdocx/src/field.rs:3417`

The source is unchanged since pass 3.

### S2, closed
`docs/hld/04-opc-and-packaging.md:2213`

The new text makes the outcome depend only on whether the full retained scope binds `w` to WordprocessingML, "whatever prefix spells the tabs root". It keeps the full declaration only when `w` is unbound, shadowed or bound to a foreign URI, "including under an alias or default-namespace tabs root". This matches `crates/rdocx/src/field.rs:13239`, where the decision is `old.namespaces.get("w")` equal to `W_NS` and nothing else.

It also matches A16:

- **(a)** is an alias `q:tabs` root that rebinds `w` to a foreign URI, so the stops declare `w`.
- **(b)** is an alias `q:tabs` root that binds `w` to WordprocessingML, so the stops carry no declaration. The old text contradicted this case and the new text does not.
- **(c)** never binds `w`, so the stops declare it.
- **(d)** is a default-namespace tabs root with a foreign `w`, so the stops declare it.

It agrees with plan lines 621 to 625. The changed lines contain no semicolon or dash.

## Nitpicks

- `crates/rdocx/src/document.rs:3014`, retained from pass 1. The private `scan` helper carries `probe` and `advance` parameters that only the cfg(test) observer uses.
- `crates/rdocx-py/tests/test_core.py:19193`, retained from pass 1. The outside-styles regex can absorb a self-closing `w:style`, which can only cause a false failure.

## Not found

The delta raised nothing new. All pass 3 conclusions on composition, the overlay mechanism, A15 to A18 and the other HLD files carry forward unchanged.

## Not completed

These items are carried from pass 3:

- A15 and A18 for the exact original four, through the external installed-public carrier successor.
- Fresh Native and CLI outputs.
- The final hash harness.
- Qualification of the seven styles hash keys.
- F286 composition.
- The labelled behaviour commits.
- The final Word, SDK, font, physical and full-union gates.

This reviewer ran nothing.
