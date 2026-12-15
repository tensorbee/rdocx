# F-X405 glossary replacement and story splice, pass 12

Reviewed four working files against 2708dd36f9da600e7bc3ff732c5d63525e51549c. The diff contains 157 additions and 33 deletions. Its binary SHA-256 is c0157b2acb8765080e5b2ea1d31ea206340a3634ca1fd1b62a5047e621e16a26.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Findings

- **D2 closed.** The negative input adds a real nonempty Word comment marker within the attributed replacement Body at `crates/rdocx/tests/regression_test.rs:68477`. The opaque carrier binds the Word prefix on its own start so the original payload survives the Body writer. The actual public replacement at `crates/rdocx/tests/regression_test.rs:68487` reaches the precise opaque-content error from `crates/rdocx/src/comments.rs:4953`. The caller checks that diagnostic and the entire pre-call package at `crates/rdocx/tests/regression_test.rs:68489`. The earlier successful replacement on the same host checks the supplied namespace, retained foreign lookalike and actual marker removal at `crates/rdocx/tests/regression_test.rs:68460`.
- **D1 and S1 remain closed.** The writer's candidate receives the supplied Body context before the expected reopened block discards its opening record at `crates/rdocx/src/building_block.rs:396`. Marker parsing uses the genuine local scope at `crates/rdocx/src/building_block.rs:383`. The complete staged equality and final commit remain ordered at `crates/rdocx/src/building_block.rs:411`. The retained physical glossary wrapper is checked at `crates/rdocx/tests/regression_test.rs:68447`. The splice guard at `crates/rdocx/src/document.rs:21924` agrees with the HLD at `docs/hld/04-opc-and-packaging.md:1023`.

## Other aspects and execution

Correctness, contract, panics, OOXML, tests, structure and hygiene have no further findings. The fixed ASCII Body QName at `crates/rdocx-oxml/src/text.rs:6862` justifies the generated opening insertion point. The two actual splice mutations use fresh inputs and check the root-binding refusal atomically at `crates/rdocx/tests/regression_test.rs:18770`. Both test fixtures operate in memory. The generated samples directory was absent after the hash run. The pinned libraries support the active sprint consumer checks.

The final canonical build log records compilation of core, the lower Word model and Native. Its public runner passed 17/17, including the attributed positive and negative in one test, the historical glossary transfer case, both splice tests and the duplicate-section case. Its hash harness reports all 49 entries match. The earlier raw-binding failure and intermediate 15/16 result retain their original source attribution. The final diff check passed.
