# F-X338 corrective text-box paragraph placement, all aspects, pass 4

Reviewed four scoped working changes against 651d1aefc. The replay change adds 30 lines and removes two. The document change makes the existing scope scanner available to replay and adds a 43-line placement helper. The public regression adds 63 lines. The HLD paragraph adds three lines in place of one.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Pass 3 findings

- **D1 closed.** Replay obtains each secondary child's actual offset in its physical containing item at `crates/rdocx/src/template.rs:2027`. The existing namespace scanner returns immediately for an empty request set at `crates/rdocx/src/document.rs:19123`. For a paired child, local bindings at the selected physical offset override the containing item's inherited map at `crates/rdocx/src/template.rs:2072`. Both scoped and ordinary alias wrappers use that result. The placement at `crates/rdocx/src/document.rs:20542` now makes its removal decision against the physical destination.
- **D2 closed.** The public regression puts the alternate Word binding and foreign conventional prefix on the intervening VML textbox at `crates/rdocx/tests/regression_test.rs:22668`. The namespace-aware reader requires a Word paragraph under each actual Word text box, checks the authored declaration, the expanded producer attribute and the absence of a temporary WP declaration, and requires exactly two such owners at `crates/rdocx/tests/regression_test.rs:22710`.

## Other aspects

Correctness, contract, panics, OOXML, tests, structure and hygiene were checked. The existing overlap and stale-source guards still protect the actual child ranges. The scoped return composes the original occurrence pieces, preserving its active operation. No new source file or disk-writing test was introduced. The HLD at `docs/hld/10-bindings-spec.md:3269` describes the corrected return to the original owner. The integrator reported the alias reproduction passing and the preceding 14 public controls passing.
