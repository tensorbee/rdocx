# F-X405 corrective duplicate section capture, all aspects, pass 9

Reviewed the working tree against cd8daa34e. The lower document diff adds 61 lines and removes 12. The scoped HLD paragraph adds two lines and removes two. This pass rechecks both pass 8 defects.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

## Pass 8 findings

- **D1 closed.** At `crates/rdocx-oxml/src/document.rs:21639` the scope cache belongs to one physical Body read. The first duplicate lazily combines the root and Body binding scopes. Both later section forms borrow the same value at `crates/rdocx-oxml/src/document.rs:21806` and `crates/rdocx-oxml/src/document.rs:21831`. The first typed section incurs no additional scope construction.
- **D2 closed in the test source.** At `crates/rdocx-oxml/src/document.rs:35056` an independent first-section-only parse measures the rest of the operation. The test adds exactly the lexical size of the required original Word alias. A fully funded duplicate must finish with the account spent. One byte less must reject the operation with the Body namespace error and leave the same account refused. The loop exercises both XML forms. An omitted capture argument breaks both the funded spending assertion and the refusal assertion.

## Other aspects

Correctness, contract, panics, OOXML, tests, structure and hygiene were reviewed. Local overrides retain precedence and the raw closure emits the bindings used by the opaque names at `crates/rdocx-oxml/src/text.rs:35071`. The added test uses in-memory input and no temporary files. The live provider recovery and qualification evidence remains relevant to the sprint. No findings.

The integrator reported 1591 lower tests and 14 associated public controls before this remediation. Execution of the newly added budget assertions was queued at the time of review.
