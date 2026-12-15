# F-X374 corrective microscope, all aspects, pass 3

Reviewed the existing shared-slot fixture, text-box fixture comment, and copied comment context assertions in document.rs against the F-X374 approved Native fragment contract. The scoped changes affect one file and three test hunks.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Correctness, contract and OOXML

The approved operation performs staged insertion and reopens the package before public installation at `.claude/plans/F-X374-design.md:275`. The F298 fixture now uses the actual staged insertion at `crates/rdocx/src/document.rs:115485` to construct two shared slot occurrences. Its independent side opens the same XML twice at `crates/rdocx/src/document.rs:115497`. Both sides use the same production operation. It retains the prefix, donor body, slot-count and sharing checks. The physical text-box occurrence test still checks the second box's ordinal and the existing duplicate drawing-id refusal at `crates/rdocx/src/document.rs:115610`. Public append and its checked save/reopen semantics remain independently covered by the F374 public controls.

The selected comment uses the approved effective compatibility context at `.claude/plans/F-X374-design.md:361`. The assertion at `crates/rdocx/src/document.rs:81523` now requires the one selected x prefix. It also retains the resolved source URI, explicitly empty default namespace, compatibility namespace, original opaque child and absence of the unrelated donor root attribute. The original G-OPAQUE and G-POPULATED inputs remain. This distinguishes copying required namespace meaning from wholesale transfer of the donor root.

## Tests, panics, structure and hygiene

The saved comment selector passed in reconcile-four.log. The corrected occurrence family ran in reconcile-expanded.log, and the F374 public fragment controls ran in the canonical qualification. The fixture invokes the existing staged insertion implementation and explicitly compares the independently allocated control. The changed code is limited to existing tests, with in-memory package and XML values. No new panic path on production input, new test entrypoint, filesystem writer or temporary fixture. No additional findings.
