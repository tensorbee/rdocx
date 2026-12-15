# F-X413c corrective singleton measurement fixture, all aspects, pass 3

Reviewed the working change against 0af6dc781. One existing Native test changes 14 lines in and 11 out. No production or baseline changes are in this correction.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

The deterministic measurement now uses the same 29.25-point width across the direct body receiver, another Arc referencing its payload, an equal newly allocated paragraph, a different input and the Native facade at `crates/rdocx/src/document.rs:85821`. At that wrap boundary the measured heights must distinguish the direct owner from an aliased request at `crates/rdocx/src/document.rs:85827`. This keeps the owner test sensitive when the paragraph mark supplies the same one-line height to both script sizes. The neighboring paragraph, grid and invalid-width controls remain in the same test at `crates/rdocx/src/document.rs:85870`.

The recorded deterministic run passed the singleton owner fixture, the ruby control and the comment ownership control. Correctness, contract, panics, OOXML, tests, structure and hygiene were checked. The test exercises the configured deterministic engine with in-memory values and creates no disk output. No additional findings.
