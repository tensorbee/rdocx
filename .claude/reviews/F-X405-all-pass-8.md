# F-X405 corrective duplicate section capture, all aspects, pass 8

Reviewed the working tree against cd8daa34e. The lower document change adds 32 lines and removes 12. The relevant HLD paragraph adds two lines and removes two. The separate comparison HLD change is outside this correction.

**Verdict** 2 defects, 0 smells, 0 nitpicks.

## Defects

### D1. Every later section copies the complete inherited namespace scope

At `crates/rdocx-oxml/src/document.rs:21641`, the duplicate-section closure reconstructs the same combined Body bindings for each Start or Empty section. `namespace_bindings` allocates owned strings for every root binding at `crates/rdocx-oxml/src/numbering.rs:724`. The merge clones that entire vector again at `crates/rdocx-oxml/src/numbering.rs:2050`. A root with one long unused namespace URI and many small duplicate sections repeatedly copies the whole unused URI before the raw helper charges the declarations it actually emits at `crates/rdocx-oxml/src/text.rs:35735`. The root and Body bindings stay constant throughout this loop. Build the combined scope lazily on the first duplicate and reuse it for the remaining duplicates.

### D2. The budget handoff can be removed without failing the new regression

The two inputs at `crates/rdocx-oxml/src/document.rs:35036` enter through ordinary `from_xml` at `crates/rdocx-oxml/src/document.rs:35040`. They check the emitted QName. Replacing the final `capture` argument with `None` at `crates/rdocx-oxml/src/document.rs:21643` still produces that QName and the same lexical bytes. The public overlap case checks the later correspondence error at `crates/rdocx/tests/regression_test.rs:432566`. Add a focused funded and exhausted shared-Body control for each duplicate form. Exhaustion at a real generated namespace declaration must refuse on that same account and leave it refused. An independently funded operation must still publish the correct XML.

## Other aspects

- **Correctness and OOXML.** The first section keeps its typed dispatch. Start and Empty duplicates enter the same raw closure at `crates/rdocx-oxml/src/document.rs:21804` and `crates/rdocx-oxml/src/document.rs:21829`. Local binding overrides take precedence and the raw helper inspects descendant uses. The HLD at `docs/hld/04-opc-and-packaging.md:406` describes those outcomes.
- **Contract, panics and structure.** The two branches pass the enclosing parse account into the same checked output-length calculation. No additional finding.
- **Hygiene.** The added regression uses in-memory XML. The local provider patch and lower test logs support the active corrective qualification. The scoped diff introduces no generated files or disk-writing test helper.
- **Evidence.** The integrator reported 1591 passing lower tests and 14 affected public controls. This pass inspected the changed code and the existing tests without running a competing Cargo build.
