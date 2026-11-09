# F-X285 reply design contract review, pass2

Verdict: zero defects, zero smells, zero nits. D285-R1 and N285-R1 from pass1 are resolved in the reviewed contract. This is a design successor review, not an implementation microscope, technical approval, executed consumer qualification or production lease.

Reviewed the full candidate `.claude/plans/F-X285-design.md`, its actual working diff and the relevant unchanged source. Frozen plan SHA256: `34cdc2e9b66f008ca5aa49ee6149424e243fb2809e581d10fac23bf6dcaf0b79`. Canonical HEAD remains305417fce60839f71d6642224d9c8729d5d42114. Only this review file was written. No source/plan edits, imports, tests, builds, timing or network were performed.

## Prior finding disposition

### D285-R1, resolved

The new A285-10 section at `.claude/plans/F-X285-design.md:185-205` specifies one actual S0 produced once, byte/hash frozen, and independently reopened by all three consumers. Each principal lane has no preliminary edits or held-view reads. Parent0, Ben/B, actual multiline text and fixed date are explicit at199. Returned ID/parent, paragraph text, metadata, anchor, six marker events, complete member names/bytes and fresh reopen projections are bound at201. A predecessor difference must be retained/reconciled, not normalized away. Missing S0 or a missing consumer result makes the gate incomplete at197. Existing separate carriers are correctly reduced to retention controls at187.

The shared refusal lane203 changes only parent to999 while preserving the same S0 and valid remaining arguments. Native Other, Python RdocxError and CLI exit1 preserve their actual distinct surfaces and same underlying message. Receiver and CLI sentinel/input checks are concrete. Python held/fresh state is a separately declared companion at205, so obtaining views cannot silently change the principal cross-consumer starting state. This closes the same-input/state requirement without a new product abstraction or expanded test matrix.

The transport is callable through current code:

- Native public reply_to_with_initials accepts the exact parent/author/initials/text/date arguments and stages independently (`crates/rdocx/src/comments.rs:1921-1934`). Its missing-parent Other message follows valid date admission at1945-1955. Error Other displays the message unchanged (`crates/rdocx/src/error.rs:59`).
- Installed Python's actual keyword signature and conversion reach that same Native entry before Conservative preparation/commit/install (`crates/rdocx-py/src/document.rs:16757-16779`). Other maps to public RdocxError with the unchanged string (`crates/rdocx-py/src/lib.rs:117-134`).
- CLI accepts the actual string/newline/initials/date/ID/output options (`crates/rdocx-cli/src/main.rs:564-590`) and forwards them at990-1013. commands.rs1716-1741 opens and calls the same Native method before publication. Existing JSON operation records can expose the returned ID and parent, while saved projections independently check them (`crates/rdocx-cli/src/commands.rs:2196-2214`). No new CLI argument is required.
- The six marker-event expectation is already asserted for the actual multiline Native reply (`crates/rdocx/src/comments.rs:5484-5500`). The plan does not invent an unavailable range/path API.

These are source-supported preparation contracts. Actual shared inputs/results, command configuration, full member equality, output sentinel preservation and installed artifact provenance remain required future observations. This review does not claim their execution.

### N285-R1, resolved

Current Dependency readiness now states the passed local F284 gate, integrationf04357ffc52b0b1e8b1383316f29f49741f0a4e2 and provider checkpoint0bbe2c955d04afa4eb85e59e5809bc7dc09b1e69 at `.claude/plans/F-X285-design.md:52`. Final qualification remains distinct. Historical initial approval/prerequisite text does not override this current actual dependency disposition.

## Unchanged contract checks

Zero additional findings. The exact empty-control-and-revision eligibility, unchanged recursive fallback, same ordered borrowed run/ordinal/reference check, consumed-path-only caller closure and explicit discarded wrapper probes remain at `.claude/plans/F-X285-design.md:152-162`. The raw marker-index shortcut remains rejected. Every paragraph's mandatory source/graph/project work and typed reference scan remain. IDs, anchors, model-loan expiry, Native/Python staging, publication and first errors are not relaxed.

A285-7/8 and179 retain positive actual predecessor builder calls, zero actual eligible-branch builder calls, positive recursive fallback, semantic checks first and branch-removal sensitivity. No fake allocation counter, entry marker or charged-reader reduction may substitute for actual call observations. Compilation and RED/GREEN are still unperformed, as215 states.

Fixed existing files and HLD03/12 remain bounded at96-97 and207. F291's overlapping file/HLD lease must end before R1 claim at213. The only formal dependency is F284. F286 private preparation does not qualify the eventual ordinary composition. Pending F295-F308 scopes remain unadopted at137.

The original79flat/5linear/both407, Issue437/445, full seven-route F276 clocks/thresholds/aggregation and final ordinary-source/full-risk union remain unchanged at21,42-48,62-69 and215. No measured latency/allocation/RSS benefit is claimed. Passing the proposed local repair cannot complete F285 without its original final numerical acceptance. Existing Source/resource/schema/native/installed/typing/archive/hosted/WASM/hash obligations remain pending by actual applicability, without a baseline rewrite.

## Defects

Zero.

## Smells

Zero.

## Nits

Zero.

This review pass ends with this file. Root retains technical approval, the exclusive claim/start lifecycle and any later remediation. The moving F291 implementation was not reviewed.
