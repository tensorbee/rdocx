# F353 scalar-lock and transaction supporting contract review, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: coherent conditional correction and transaction direction. It is not implemented caller routing, a same-ledger concurrency proof, resource sufficiency or whole G3/G4 closure. I authored earlier independent supporting reviews, not this proposal or Q421's registered design correction.

## Authentication and actual census

Read HANDOVER first, full CONTRACT/CALL-CENSUS/PINS, current relevant plan/progress, finite output roster and actual lower/revision/dependency source. The report was absent and Git-untracked. Manifest `76c7d9ea0caf869f80267b30c8cd46353d0aeb9d9671f8b0712a1868683b7f15` authenticates all four members. All25 current pins match hash/length, including locked quick-xml writer source. Historical plan records match their actual prior packets and remain distinguished from current70abdf07.

Independently reproduced the complete198 literal pattern/path/line/text rows across lower Rust sources. This establishes the stated static census only. Definitions, test rows and lexical enclosing-function labels are not typed call reachability, executed coverage or concurrency proof.

Let P mean `.claude/scratch/F-X353-scalar-lock-transaction-contract-20261121/CONTRACT.md`.

## Q421 frame correction and lifetime boundaries

The overlapping-root save/restore trace identifies a defect in the proposed singleton registry frame, not a shipped race. The actual RevisionReadContext contains registry Weak and maps but no normalized work. Its public physical getter uses that registry-only context (`crates/rdocx-oxml/src/revision.rs:339`, `:359`, `:873`). Overlapping registry getters therefore do not alone prove overlapping normalized transport slots (P:9, P:11).

The proposed stack frame gives independent roots separate pending destinations. Explicit private joins/getter handbacks route failures to the actual root after releasing registry/capture guards. Owned lifetime-free inputs, Sources, revisions, emissions and outputs do not secretly retain a stack borrow or gain a public lifetime parameter (P:30 through P:38). Owned creation IDs/Pending and explicit extraction/discard/immutable-handoff observation replace an ambient inbox, without a heap frame token, TLS or a new public carrier.

The former public-getter old-Err/old-Ok mutation precedence remains explicit. Joined inner helpers do not select new errors before the complete old owner. Exact revision/placeholder/parser and output caller threading remains required source work, with no implicit assertion that the current scope already covers it.

## Scalar identity, exact bytes and finite reachability

Contribution and demand remain distinct. A legitimately changed current Field may spend previously earned same-key B with G=0, but key presence/byte equality/ambient parent state cannot qualify its scalar output. The private borrowed publication retains the actual Field/frame/emission while capturing immutable facts, releasing registry and temporary upgraded Arcs before normalization/writing (P:42 through P:78). This stabilizes that borrowed value, not Native installed-model/package membership or every forwarding entry.

The finite output roster includes the important private record that survives a generic callback through immutable bytes. It requires Pending observation before that handoff and at later mutation/extraction rather than pretending all records die before callbacks (`.claude/scratch/F-X353-G3-B2-closure-supplement-20261121/OUTPUT-ROSTER.md:20`). P:84 preserves exact stops for a same-ledger independent root or mutable-output escape. Source must prove routing and nonescaping applicability. Cell/Arc syntax and serial filtering are not a substitute.

The event distinction is source-backed. write_word_value reserves escaped payload before construction, while quick-xml writes wrapper/payload/suffix as separate chunks. Unescaped Text has no early reserve. Escaped Text does (`crates/rdocx-oxml/src/text.rs:6119`, `:6185`, `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0/src/writer.rs:261`). P:108 through P:116 preserves those actual debit points, explicit raw/Unknown segments, delimiter transport and configured suffixes. Matching a common delimiter byte alone cannot establish ownership. No generic callback receives a held registry/capture/normalization guard.

The single normalized entitlement ledger, active-part filtering, Unknown-first base demand, same-key-only residual spending, immediate conversion consumption and prepaid/retained/final zero demand remain coherent (P:102, P:104). Scalar/mapped output earns neither contribution nor semantic ingress.

## Lock order, errors and staged append

Current write acquires normalization before capture and advances mapped state before later failures (`crates/rdocx-oxml/src/text.rs:3740`, `:3797`). P:120 through P:134 retains that lock direction, releases other capture/registry guards before handback, and preserves actual local/aggregate/overflow/map/capture first errors. It correctly does not invent an unconditional current sticky-refused early check that would alter old zero-charge behavior. New qualified credit use still cannot bypass sticky state.

WordSourceMap::extend is genuinely nontransactional: pieces mutate before later event/owned/publication/window offset checks, with length assigned last (`crates/rdocx-oxml/src/document.rs:749`). The proposed prepared append stages only suffix patches, last-row updates, exact arithmetic/coalescing and capacities, not a cloned destination map. Its consuming commit is private, non-Clone and Result-free. The actual methods do not exist yet (P:138 through P:160).

Old append errors retain their real prefix/cursor effects by executing the old path before any new conversion commit. New metadata failure remains Pending under the adopted old-only owner rule, with no fabricated rollback or credit debit. The design explicitly requires all final capacity/field/cursor work to precede commit and forbids a postcommit fallible proof step (P:162 through P:166). Implementing and validating that protocol remains substantive work, not discharged by naming a packet.

Exact immutable facts attachment, frame/handback threading, event/sink routing, staged map/cursor append, new allocation/error behavior and normalized-ledger applicability are the pre-source stops (P:174). Actual counters/bytes/maps/old partial effects, reentry and overlapping-root qualifications at P:172 remain future evidence. Costs, F333/F362 binding/budgets, capture/Complex source proof and every backend/A1-A10/LOCAL/scoped/HLD/microscope/full/final rider remain open. No source modification or execution occurred in this review.
