# F-X387 Q1675 test callability source pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Root independently assesses the bounded test correction authored by f401. This is not a replacement for the independent review of the complete F387 implementation. Only this review file is written during this audit.

Authenticated all17 members of `.claude/scratch/F-X387-Q1675-callability-source20-20261130/MANIFEST.json` and compared its full AFTER source with the actual worker. Current comparison source is `24ca2606d002685178a251ce6ccbb9502c2fe38eb4155596e23c7e88eddde38d`. Read the actual before/after diff, preservation record, public staging clone implementation and installed quick-xml0.42 attribute API.

The five new-test clones now call the existing direct-return clone_for_staging method at `crates/rdocx/src/document.rs:29794`. This preserves package and typed state while discarding derived layout caches, as required for independently serialized custody snapshots. The three setup calls at `crates/rdocx/src/comparison.rs:42191` and the two later custody calls at :42243 retain the existing to_bytes Result handling and exact comparisons. There is no invented Document Clone implementation or weakened assertion.

The qualified retained-property attribute read at `crates/rdocx/src/comparison.rs:42269` uses normalized_value with Implicit1_0 and retains its unwrap and owned string conversion. The pinned quick-xml0.42 API supplies this signature. The actual synthetic expected note values have no XML whitespace normalization distinction, and the qualified element and attribute checks remain intact. Shipping code and all other tests are unchanged by this bounded diff.

The prior actual compiler failure remains failed. No fresh Cargo check, catalogue or body ran during this review. The seven requested bodies, all wider acceptance and full working/scoped/final gates remain pending. No semantic GREEN or completion credit is granted.

Review END.
