# F-X355 and F-X419 implementation microscope, pass 6

**Reviewed**: the integrated Word remediation against `6d4050f6a4704fba6f4c539c87472da5aa309616`.
**Reviewer**: Codex, independent read-only review of the integrator's patch.
**Verdict**: 2 defects, 0 smells, 0 nitpicks.

## Defects

### D1, Direct reads retain an empty inherited namespace binding

`crates/rdocx/src/document.rs:57935` builds the direct fragment scope from `document_namespace_scopes` and local declarations. The opening scanner retains empty URI entries (`crates/rdocx/src/document.rs:3847`), while the whole-story scanner removes them (`crates/rdocx/src/document.rs:30855`). A direct paragraph with its own `xmlns:x` under `w:body xmlns=""` therefore gets an extra default undeclaration if the paragraph has no local default. `FragmentNamespaceClosure` appends that entry because the paragraph opening did not declare the empty prefix (`crates/rdocx-oxml/src/document.rs:6886`). The direct and whole-source XML must agree. Remove empty bindings after merging or use the whole-story scanner's existing update semantics at the selected starts. Cover a body default undeclaration alongside the selected paragraph's local declaration.

### D2, An earlier nested body can supply the direct paragraph's scope

`crates/rdocx/src/document.rs:3219` accepts the first Word `body` at any depth. The document model skips an unrecognized outer child as a subtree (`crates/rdocx-oxml/src/document.rs:37905`). If such a child before the real body contains a nested Word `body`, the fast XML read can take that nested body's bindings even though the paragraph source proof points at a child of the real body (`crates/rdocx/src/document.rs:57935`). Select the actual direct body start or use an existing authenticated opening record tied to it. Cover an earlier nested body with a conflicting binding followed by the actual body and a locally declared paragraph.

## Verified boundaries and pending checks

- The current-part, birth, direct-target and range proofs remain material to source admission. The namespace-scope read no longer traverses preceding paragraph siblings. The regression selects the last paragraph with a local declaration at both 100 and 400 paragraphs, checks the prefix-scan byte counter, and compares complete XML against the whole-story reader (`crates/rdocx/src/document.rs:54708`, `crates/rdocx/src/document.rs:139601`). D1 and D2 concern the selected ancestor bindings, separate from the closed preceding-sibling scan finding.
- Phase two refreshes a phase-one block for a released prefix only when its emitted bytes contain that declaration name. The lower writer checks the exact namespace attribute and only suppresses a redundant trailing declaration. An incidental substring match can increase work without skipping a needed refresh. The integrator's traced `Cell.text` reproduction observed four child serializations at both input sizes after the `w15` refresh correction (`crates/rdocx/src/document.rs:48162`, `crates/rdocx-oxml/src/text.rs:45099`, `.claude/plans/F-X355-design.md:5765`).
- The F-X419 plain qualification rejects paragraph-mark revision markers, changes and retained XML. The existing document-scoped owner fallback and its complete fingerprint comparison remain in place (`crates/rdocx/src/document.rs:15988`, `crates/rdocx-py/src/document.rs:5853`, `crates/rdocx-py/src/document.rs:6571`).
- The section XML check permits declaration ordering and the expected `sectPr` wrapper alias. It still compares retained child bytes and independently checks parsed XML semantics and atomic refusal (`crates/rdocx-py/tests/test_core.py:13016`). The integrator reported 19 targeted XML and owner-inventory passes on the prior wheel. Final local suites and hosted CI remain pending.
