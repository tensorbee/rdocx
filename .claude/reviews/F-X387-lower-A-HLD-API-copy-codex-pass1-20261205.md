# F-X387 lower-A HLD/API copy, codex pass 1

**Reviewed**: the unapplied five-file proposal, all 28 authenticated manifest members, complete forward changes, source/API map, immutable current79a lower/core API and selected maintained-client protocol.

**Verdict**: 1 defect, 1 smell, 0 nitpicks. No source or documentation was fixed. The proposal remains unapplied.

All proposed HLD line citations below are relative to `.claude/scratch/F-X387-LOWER-A-HLD-API-COPY-PROPOSAL1-20261205/AFTER/`. Source citations are relative to `.claude/scratch/F-X387-Q2606-LATE-ERROR-CHILD-OWNED-CONTROLS1-20261205/SOURCE/`.

## Defects

### D1, the public-client paragraph requires a catalogue absent from its actual protocol

`docs/hld/12-testing-strategy.md:423`

The paragraph specifically describes the maintained external Rust client, then makes whole-case catalogue/body summaries mandatory. The approved Q2332 REQUEST has maximum_children2 and order COMPILE then BODY. The current concrete client preparation preserves that exact direct-rustc protocol. It compiles a normal Rust main and executes it once, with no libtest catalogue or whole-case test summary. Requiring such a summary here would reject the actual selected protocol or require an unauthorized third child and different harness.

State the client's actual compile outcome, single BODY outcome, reached assertion/scenario limits, emitted original/copy custody and source/config/index/mode qualification. Keep catalogue and whole-case summary obligations explicitly attached to the separate lower/Native regression cohorts. Do not imply that client success supplies those cohorts' semantic evidence.

Protocol evidence is `.claude/scratch/F-X387-Q2271-reconciliation-proposal-20261203/PAIRED-IMPLEMENTATION/Q2332-CONTEXTUAL-CAPTURE-CLIENT-PREPARATION1-20261204/REQUEST.json:4`. Current controller evidence is `.claude/scratch/F-X387-current43-maintained-client-preparation3-20261205/REQUEST.json:5`.

## Smells

### S1, distinguish absence of the observer from a None event notification

`docs/hld/10-bindings-spec.md:4104`

The public signature directly above contains both `observe: Option<...>` and the callback's `Option<&Event>`. The sentence "Callback None records a real read attempt" does not identify which Option it describes. The later "Ordinary None keeps the inactive path" does not resolve that distinction. This risks documenting an active attempt callback for observe=None, contrary to the zero-optional-observer path.

The source is unambiguous. At `crates/oxml-core/src/raw_xml.rs:257`, observed_before is computed only for an installed observer. At `:258` an actual Some callback receives `notify(None, ...)` before the original read. At `:274` that installed callback receives `notify(Some(event), ...)` only after an Ok event and before output. With observe=None neither callback invocation occurs. State those two levels explicitly. The fifth transcript_work Option is independent and should remain named independently as it already is in the next sentence. No implementation fault is alleged here.

## Checked without additional findings

The five files state lower/core ownership, DATA without Source or current-publication authority, actual copy/event/index domains, conditional None versus proved empty context, weak membership and retained lifetime, old Result/error order and charged successful prefixes before later failure. They retain rich versus conservative child-owned refusal and unsupported old recursive marker geometry. They do not declare Native-B, installed public consumers, provider readiness or final acceptance complete.

The five-operand core signature agrees with the frozen implementation. Its legacy wrappers retain the old surface. The public descriptor list names the current 15 types. The 66 listed FieldInputReadWork fields match the complete frozen public struct in declaration order, with no missing or extra field. The document, Field receipt and protection endpoints match the independently assessed maintained client. Numerical work is described as actual named operation/payload/backing metrics rather than CPU/RSS or an allowance increase.

Root BEFORE files and worker frozen HLD5 are explicitly distinct. The proposal requires beforeimage reconciliation and does not authorize overwriting Root-integrated documentation with worker copies. No additional Root-versus-worker reconciliation finding is established.

No runtime was run or inferred. Actual43 lower feedback and clean API source assessment do not establish the pending external client outcome, Native-B or full provider acceptance. Only this new review file was written. Review phase ENDED.
