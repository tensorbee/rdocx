# F-X398 Q990 split premise review, pass 1

Verdict: 0 defects, 0 smells, 0 nitpicks in this bounded test-only proposal. Approval covers correcting the optional shared-span premise and running the specified existing groups body. It does not qualify the unvisited split or later stages.

## Authenticated state and complete change

Authenticated all26 ordinary members of active398 F-X398-Q988-A-runtime1-20261125, MANIFEST SHA-256 `59e7301f7d55331c0adc448c672bbba6e8aafabc0c7894ef71a3d100bfa7b34c`. Actual BODY.stderr:3 and:4 record completed shared insertion and deletion, each5logical/3physical with2real descriptors and receipts. The next failure is the common optional shared-span unwrap at BODY.stderr:6. That is an actual test-premise failure, not evidence that split grouping or restoration passed.

Authenticated all12 ordinary members of F-X398-Q990-split-premise-proposal1-20261125, MANIFEST SHA-256 `362d15371ad9b0d6f74a7ea899746babdd8caef9a8c4c82923e9cb590701ea3d`. Live baseline10 matches the proposal source pins, including comparison696126981bae8ccf2a90f7921066ce0c2f3799d9aaf707e3b2940ce33014bb3e. Read the full before/fixed source and both diffs. Independently verified the unique formatted literal produces candidate `e2ddcc5ede7451b4ba51dfcbeec0469a0914f87f74426fa75212cca21bf05f7a`, its exact inverse reproduces the entire696 source, and complete generated forward/inverse diffs match the retained files. The only changed region is inside the existing test. All production code, stage/receipt consumers and other9 pins remain unchanged. Evidence: proposal FORWARD.diff:1, LITERAL.json:1 and SOURCE-PINS.json:1.

## Actual API distinction and retained positive proofs

Active398 `crates/rdocx-oxml/src/text.rs:22919` describes materialized outside runs for one intact physical span. At:22925 the API explicitly permits None for an absent, changed or unproved span. At:22931 it returns None when field_span_at cannot establish that span. A parsed split complex Field is not guaranteed to supply this optional shared-span observation. The separate source replacement API at:22973 has a real Field fallback at:22997, returning actual source/replacement material and logical coverage. These APIs provide different observations. None is not permission to fabricate ownership or skip a required positive.

The moved assertions remain exact in the shared branch at proposal fixed-comparison.rs:27731. Shared coverage and fragment vector length still equal5, entries1/3 remain None, and entries0/2/4 remain Some. The split branch at:27739 explicitly requires the observed optional None. Its existing independent positives remain at:27746: actual parsed Field content, complex kind, real source owner, current cached result7, real source replacement equal to unchanged source, and5physical source runs. No positive is replaced by the None assertion.

Common checks at fixed-comparison.rs:27714 retain logical slots, two actual hyperlink descriptors with exact extents, independent tail and physical source count. The real replacement API at:27769 still must return logical_count and one actual pair. Both semantic directions still call qualify at:27777. All subsequent group membership, source/staged extent, receipts, restoration, zero-width, public held-refusal, childless raw and noMutation assertions are byte-exact. They remain obligations and cannot receive credit before actual execution reaches and passes them.

## Scope and execution limit

This proposal corrects a fixture-specific optional API premise. It adds no Source flag, parser, serializer, owner search, model edit, source-copy permission, changed expectation for production refusal or generalized split-owner rule. Shared positives remain strict. The canonical Q990 registration is a separate Root action. No review verdict converts the existing shared private stage success into public lifecycle acceptance.

BATCH.json:1 retains the same groups body after fresh prerequisites and stops at the first new unproved premise. Candidate remains scratch-only, unapplied and unrun. Lifecycle, current edits, namespace controls, mutations, scoped verification, full independent microscope and final gates remain separately pending. PROOF.json:1 records rustfmt0 and forward apply-check0, which are retained proposal observations rather than newly executed checks by this reviewer.

Defects: 0. Smells: 0. Nitpicks: 0. End of this review pass. No source, progress, runtime, Cargo, process or executable operation was performed.
