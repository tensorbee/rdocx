# F-X355 and F-X419 implementation microscope, pass 7

**Reviewed**: the integrated Word remediation against `6d4050f6a4704fba6f4c539c87472da5aa309616`, following the two findings in pass 6.
**Reviewer**: Codex, independent read-only review of the integrator's patch.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

| Pass 6 finding | Resolution verified |
|---|---|
| D1, Empty inherited namespace binding | The direct reader applies the selected opening's declarations after the body scope and removes empty URIs after resolving the binding for each prefix. This matches the whole-story reader's undeclaration semantics while preserving declarations already written on the selected opening. The integrator reproduced the extra `xmlns=""` in the old Python path. See `crates/rdocx/src/document.rs:57937`, `crates/rdocx/src/document.rs:30855` and `crates/rdocx/src/document.rs:139636`. |
| D2, A nested body supplying the direct paragraph's scope | The shared opening scanner accepts a Word body only with one ancestor for both start and empty tags. It continues past a nested decoy and returns the actual body bindings. The checked main-part open, generated wrapper and publication consumers all expect the body directly under the part root, consistent with the document reader skipping unknown outer subtrees. See `crates/rdocx/src/document.rs:3219`, `crates/rdocx/src/document.rs:3238`, `crates/rdocx/src/document.rs:11512`, `crates/rdocx/src/document.rs:44698` and `crates/rdocx-oxml/src/document.rs:37905`. |

At 100 and 400 paragraphs, the combined control authenticates the last paragraph's original opening, checks that the direct XML equals the whole-story result, rules out both the spurious default declaration and the decoy binding, and requires zero sibling prefix-scan bytes. The 8 targeted native cases passed on the patched source, as reported by the integrator. See `crates/rdocx/src/document.rs:139605` and `crates/rdocx/src/document.rs:139630`.

The phase-two refresh keeps the emitted declaration-name check for each released prefix, with four child serializations at each size in the earlier traced `Cell.text` reproduction. The plain-table guard still declines retained paragraph-mark revisions and preserves exact piece versus whole-source fingerprints. The section check still compares retained child bytes and expanded XML semantics across the allowed wrapper differences. See `crates/rdocx/src/document.rs:48164`, `crates/rdocx/src/document.rs:15998`, `crates/rdocx-py/src/document.rs:6571` and `crates/rdocx-py/tests/test_core.py:13016`.

The 19 Python XML and owner-inventory cases and all 5 staging cases passed on the earlier wheel before D1 and D2 were corrected. They do not establish a fresh wheel result for this patch. Final local suites and hosted CI remain pending.
