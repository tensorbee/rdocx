# F-X362 integration, all aspects, pass 10

**Reviewed** the combined checkout against sprint `29d39a7b3` and worker
`466a9b6bd`. The change from the sprint parent covers ten product, test and
HLD files, 3,642 insertions and 700 deletions. Pass 9 covered the worker
implementation. This pass covers its integration with the subsequent sprint
corrections, including the checked textbox return.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

The physical item records its own complete source range at
`crates/rdocx/src/document.rs:24412`. Its scoped producer checks the actual
parent slice and operation before installing a borrowed view at
`crates/rdocx/src/document.rs:24107`. The adapter at
`crates/rdocx/src/template.rs:2330` borrows that item's checked bytes. The
placement code reads authored root declarations from those bytes and splices
the formatted Source through the active operation at
`crates/rdocx/src/document.rs:20697`. It gains no fresh source credit.
Secondary physical textbox copies use their own range and inherited frame at
`crates/rdocx/src/template.rs:2143`. The related-scalar shortcut admits only
header and footer stories at `crates/rdocx/src/template.rs:2029`.

The parser takes the physical read's capture from its context at
`crates/rdocx-oxml/src/document.rs:21891`. Both duplicate section event
forms reach the same lazy merged scope and debit that capture at
`crates/rdocx-oxml/src/document.rs:22066` and
`crates/rdocx-oxml/src/document.rs:22091`. The retained section fixture at
`crates/rdocx-oxml/src/document.rs:35295` exercises both forms, checks
expanded Word identity and measures exact-fit and one-byte-short outcomes
against the first-section-only control.

The public textbox tests check the authored local declaration on both
physical paragraphs and the complete paired XML at
`crates/rdocx/tests/regression_test.rs:22712` and
`crates/rdocx/tests/regression_test.rs:22963`. The public cold and BOM
fixture retains exact original part bytes, callback counts, distinct
parsed fields, real six-item expansion and failure atomicity at
`crates/rdocx/tests/regression_test.rs:434160`. Checked correctness,
contract, panic safety, OOXML, test strength, structure and hygiene.

The worktree has no generated samples or untracked test artifacts. The
integrator removed the merge preview. The remaining worker evidence
directory holds the restoration, mutation, installed binding and replay
records used by the active sprint gates. The added public test creates no
temporary files. The integrated Cargo prefix has its own build and result
logs, separate from the worker's qualification.
