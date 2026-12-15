# F-X405 glossary replacement and story splice, pass 11

Reviewed four working files against 03d37cbf9, with 140 additions and 33 deletions. The binary diff SHA-256 was e6dd07cd300e99050cc7a4d6717c8c1a09dc18cb3f39bdfa814b5156b673953e.

**Verdict** 1 defect, 0 smells, 0 nitpicks.

## Tests

- **D2 remains open for the public negative case.** The implementation now checks the actual opening declarations, supplies a missing Word binding and propagates marker-removal errors at `crates/rdocx/src/building_block.rs:382` and `crates/rdocx/src/building_block.rs:388`. The public input at `crates/rdocx/tests/regression_test.rs:68432` contains three empty Word markers and a foreign lookalike. Its returned block, physical namespace and surviving children are checked after reopen at `crates/rdocx/tests/regression_test.rs:68444` and `crates/rdocx/tests/regression_test.rs:68460`. The old negative at `crates/rdocx/src/comments.rs:12797` calls the lexical helper directly. It bypasses the replacement's Body writer, scope preparation and staged mutation. The public attributed route still needs the reached opaque-content diagnostic from `crates/rdocx/src/comments.rs:4953` and exact destination bytes before and after refusal. No production fault found in the revised error propagation.

## Closed findings

- **D1 closed.** At `crates/rdocx/src/building_block.rs:393` marker omission replaces only content and section properties. The candidate receives the complete supplied Body at `crates/rdocx/src/building_block.rs:396`. Only its comparison value relinquishes the opening record at `crates/rdocx/src/building_block.rs:399`. The reopening check at `crates/rdocx/src/building_block.rs:411` still compares every remaining field before committing. The positive fixture verifies the original glossary wrapper, supplied child namespace, absence of the private main-Body attribute and exact marker survivors at `crates/rdocx/tests/regression_test.rs:68447` and `crates/rdocx/tests/regression_test.rs:68473`.
- **S1 closed.** The HLD states the physical wrapper and namespace policy separately at `docs/hld/04-opc-and-packaging.md:781` and `docs/hld/04-opc-and-packaging.md:1023`. The corrected splice comment at `crates/rdocx/src/document.rs:21917` agrees with the adjacent root filter.

## Other aspects and execution

Correctness, contract, panics, OOXML, structure and hygiene have no additional findings. The generated Body has a fixed opening QName at `crates/rdocx-oxml/src/text.rs:6862`, so the byte insertion position at `crates/rdocx/src/building_block.rs:386` falls on an ASCII boundary. Explicit local bindings are read on the actual start event at `crates/rdocx/src/document.rs:18979`. Both actual splice producers start from fresh documents at `crates/rdocx/tests/regression_test.rs:18770`. The tracked tests use in-memory package data. The diagnostic and build logs remain active evidence for the original and intermediate failures.

The attributed public test failed on the earlier source, failed again in the intermediate 15/16 group with the retained raw XML binding error and passed on the subsequent build in canonical-glossary-attributed-scoped.log. That final invocation selected one test. The full sixteen-case group has no final-source result in the logs examined. The current diff and prose checks passed.
