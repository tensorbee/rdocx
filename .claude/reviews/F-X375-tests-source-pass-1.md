# F-X375 tests-only Source assessment, pass1

## Verdict

1 defect, 0 smells, 0 nitpicks. D1 is a missing contract discriminator in the
tests-only candidate, not a product implementation or executed fixture defect.
Preserve this packet and revise the owned tests in a separate author phase.
No compile, Base RED or product-fix grant follows this review.

W denotes `../rdocx-s961-f-x375-codex`. P denotes
`W/.claude/scratch/F-X375-tests1`. Read HANDOVER first, the approved sole plan,
all693lines of the three owned blocks, their complete insertion patches,
scope/format/static-parse records and actual current Native/lower/Python caller
paths. PR448 intake assertions remain historical, not current acceptance.

HANDOVER SHA-256:
`4ee06da5131e1e4f7d2e4eff891a1568222fa2baf71b9f11f0bf622ee5f859c8`.
Manifest SHA-256:
`8b2b1739aca9f7c03d3361a37f7a78e4d1f1f9108c12f1b4a85b1cad17b35907`.
Approved plan identity is821f9673. The source candidate is uncompiled and
unexecuted.

## Defects

### D1, Control-aware helpers are tested without their six setter publishers

**Citations**: `.claude/plans/F-X375-design.md:207`,
`.claude/plans/F-X375-design.md:246`,
`W/crates/rdocx/src/table.rs:3817`,
`W/crates/rdocx/src/table.rs:3905`,
`W/crates/rdocx/src/table.rs:3982`,
`W/crates/rdocx/src/table.rs:4049`,
`W/crates/rdocx/src/table.rs:4094`,
`W/crates/rdocx/tests/integration_test.rs:53407` and
`W/crates/rdocx-py/tests/test_core.py:25729`.

The only new fixture carrying parsed row controls is
row_boundary_helpers_preserve_control_order. It directly calls remove_row_cell
and insert_row_cell. The actual span growth/narrowing and leading/trailing
omission increase/decrease fixtures contain raw markers but no row controls.
The public saved/reopened and Python fixtures likewise contain only raw
permission/bookmark endpoints. Thus there is no new assertion that any of the
six actual setter directions transports content_controls correctly.

Approved A5 explicitly covers private helpers, actual Native setters and saved
rows, and rejects rebasing raw markers alone. A wrong repair that makes the
helpers fully correct but independently updates only extra_xml in the six
setter branches can satisfy these new helper/raw setter cases while leaving
row controls at stale positions/ordinals. The direct helper test cannot detect
that caller bypass. Current row_cell_ranges/validate_table_topology do not
apply the column-edit content-control refusal, so that refusal cannot supply
missing setter evidence. This is static test coverage analysis, not an
unexecuted admission/success claim for the proposed empty-control grammar.

**Required correction**: within the existing owned carriers and selectors,
exercise the approved finite admitted empty controls through the actual span
and both omission setter round trips, with boundary/control ordinal and
serialized order/payload assertions. Include controls at affected leading,
intermediate and terminal boundaries so both insertion ties and removal
coalescing are decided. Retain existing grammar-premise checks and distinguish
setup/refusal from semantic RED. At least the saved-row route must carry the
same control contract rather than inferring it from direct helper success.
Name the wrong caller-bypass/raw-only implementation these assertions reject.
Do not add a new module/API, broaden control admission or change F293 policy.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Source and discriminator assessment

The three patches are pure owned insertions. Removing their entire inserted
blocks including their added separator newline reproduces complete before
hashes b8506049 for Native table,312e2f24 for integration and63b9bab7 for Python.
All original product and test bytes in those carriers remain exact. Packet
catalogs record5131tracked members and5128other unchanged records. Root owns
the independent full-catalog authentication. Lower and Python binding product
code are unchanged. No donor universal classifier or new shipping module,
binary, dependency, public omission API or baseline was adopted.

Raw span cases use literal affected boundary positions, one/many consumed
empty cells, distinct widths, origin/survivor payload and actual qualified
serialized child names. Growth and None narrowing assert different insertion
ties. Leading/trailing omission increase/decrease tests retain survivor order,
raw bytes/root sentinel, terminal coordinates, Some0representation and exact
restored widths. Those are discriminating raw-boundary tests. Qualified foreign
lookalikes and nested opaque bytes in the helper fixture are not interpreted as
Word markers.

The helper control fixture pins six actual parsed controls before mutation,
interleaves storage across two boundaries, requires left/right serialized
concatenation, right raw-before offsets and equal-ordinal order, and checks
unchanged control payload. That is a substantive helper discriminator, with
D1's publisher composition gap still open. The private zero-cell old
after-children tie uses the current three-argument insertion API. The new
before-children fourth argument is explicitly a fixed-phase control to add
after product repair, not a nonexistent-API Base compile failure counted as RED.

Atomicity cases preserve whole original CT_Tbl after a legal first candidate
removal followed by whitespace refusal, for leading, trailing and span paths.
The invalid-zero span case preserves its original first error before missing
row/cell checks. Existing finite F293 and issue432 controls remain byte-exact
and still require actual selection/execution. These new cases do not repair
or qualify separate F376/F379 semantics.

Native integration uses existing Document/table_mut setters, actual package
save/reopen and literal serialized positions in all three modes. The unrelated
direct body paragraph at physical slot1 and independent clone are compared.
Native exported fixtures use six create_new paths under an optional existing
Root-supplied F375_NATIVE_FIXTURE_DIR. That is future artifact output, not
evidence currently present or authorization to create a directory/target.

The Python carrier uses actual public set_cell_grid_span with required row,
col and span arguments, positive/negative physical coordinates and None
narrowing. Direct, nested and relationship-owned footer selection are distinct,
with an unrelated table sentinel. Held handles must stale on count change,
fresh handles observe exact physical cells, refusal preserves bytes/live state
and same-count property adoption preserves the held owner. Existing binding
code at table.rs:1137 supports these staged Conservative/property paths.
All actual extraction/types/admission/publication remain pending execution.

Python does not invent omission setters. Its direct parameter reads the actual
Native-produced leading/trailing edited artifacts, requires literal qualified
row order, and compares that row after Python save. Root must bind the six
Native artifacts to the actual integration source/build/log before installed
execution. Static file availability or another package with matching names is
not such provenance. Final installed versions, typing and native/binding union
remain due.

## Limits and handback

Scratch-block rustfmt and Python ast.parse are recorded author observations,
not types, grammar, selector membership, fixture admission or semantic results.
No Rust/Python test, Cargo, script, formatter, import, target/process probe or
artifact execution occurred in this assessment. Only this review was written.
No Source/status/scratch changes, cleanup or commits occurred.

Actual positive selectors, valid-premise Base RED, fixed outcomes, compiled
mutants, installed bridge, scoped/HLD/microscope/integration and all named final
schema/Word/installed/typing/Source/resource/hash49/CI/SemVer/F286/full-verify
debt remain pending. Review ends and ownership returns to INT for distinct
tests-only remediation.
