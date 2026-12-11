# F-X390 native12 actual compilation assessment

Verdict: confirmed existing Q1172 diagnostic ownership finding. No Q1167 or Q1168 runtime observation was produced. Zero additional defects, zero smells and zero nitpicks.

Independently authenticated all15 runtime payloads against manifeste0f22f2493bc0fd70e65ca5b7cb42d711b4ea7e9c008b8ca771975b790a42731. The single LIB receipt is started/waited/exit101 with exact guards, equals RESULTS and joins both raw streams. Initial, LIB PRE/POST and final source234/configuration/membership maps agree. Artifact remains null. No target or executable was queried.

The actual compiler JSON has exactly one error: E0382, borrow of moved self.package, at `crates/rdocx/src/document.rs:33376:55`. The existing in-memory reopen branch at33346 calls OpcPackage::reread, whose receiver is owned at `crates/oxml-opc/src/package.rs:965`. That moves the package field. The new later staged_main diagnostic then tries to borrow that moved field. Other remaining Document fields are distinct from this package-field move. The prior Q1171 JSON grouping error is not reported in this attempt, but the overall build still fails and supplies no current test artifact.

The bounded correction is a presence-gated owned snapshot of the actual staged main XML before the existing consuming reread. Use that same observed string in the Err diagnostic afterward. Preserve the existing package move, reader, stage, actual Result and error propagation. Do not follow the generic compiler package-clone suggestion, add an alternate read, serialize again, change the guard or invent Source authority. Capture only the diagnostic operand needed across its actual last-use boundary.

The controller correctly stops after LIB101. CAT1-3 and BODY1-3 are all UNVISITED. Diagnostic completeness is false and the compile fatal remains explicit. Namespace fixture qualification, actual repeat direction/receiver/baseline/staged data and alias decline observations do not exist in native12. This is a diagnostic compilation failure, not semantic RED or a changed product lifecycle.

Preserve comparisonda2e7f95, Documentdf121867, complete compiler raw and checked receipt. A distinct narrow source successor and independently assessed controller rebind precede any next Root grant. Actual compilation/capture, later causal repair and ordinary strict/affected qualification, meaningful mutations/restoration, integration reconciliation and all final gates remain pending.

END. Only this assigned canonical report was written and prose-checked. No worker/source/test/plan/progress/scratch edit, target query, driver import, Cargo/native/helper/Source execution, rerun or remediation occurred. Report-only lease released to INT.
