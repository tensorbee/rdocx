# F-X357 full working microscope, pass 3

**Reviewed:** Actual host codex, independent F357 nonauthor. Affected full-six-aspect assessment of Root's scoped-lint remediation, including sealed supplement2, with prior full working review carried only through exact unchanged scope.

**Verdict:** 0 defects, 0 smells, 0 nitpicks. The combined changes preserve behavior and prior bounded functional/fault applicability. No fresh functional result or Clippy success is inferred. No additional affected functional replay is required solely for these equivalent changes.

## Immutable scope and source joins

Read canonical microscope/WORKFLOW and `.claude/scratch/F-X357-lint-remediation1-20261128/HANDOVER.md`, then supplement `.claude/scratch/F-X357-lint-remediation2-20261128/HANDOVER.md`. Authenticated all43 packet1 members, manifest `de71213ace17b687ad0afbd2d593044d739e445273c64174c18b7a536e94ab08`, and all8 supplement members, manifest `56e69d4b1c1913c6342624b69eca80ca7df60400422dd5714952fcaac6d4a498`. These are canonical immutable packets. No live source or target was inspected.

Reviewed all seven BEFORE/AFTER/FORMATTED images: lower borders, document, numbering, paragraph_properties, run_properties, styles and table. Independently reapplied the178 machine spans in memory against their exact before bytes. They reproduce packet1 AFTER except the one explicitly identified manual mapping union. This confirms the136 MachineApplicable diagnostic changes, not136 unrelated guessed edits. Their categories are87 identical sentinel expressions,27 final-use Option borrows,21 nested-if diagnostics comprising63 spans, and one Option fallback expression. The137th diagnostic is the manual branch union.

Packet1 BEFORE hashes match actual Native40 pristine guards. CURRENT-233-PINS independently differs from that actual guard at exactly these seven source paths, and its other226 entries remain exact, including Native348a, Core QName/text visibility, four HLD files and sole worker plan. Packet1 FORMATTED hashes match those seven current pins. Formatting is preserved separately from literal edits and changes layout rather than policy.

Supplement2 styles BEFORE is byte-identical to packet1 FORMATTED styles51542a4c. Its current formatted SHA is `dc2f73fb65ce951a27acabf6c5184da6259456e9381939897ca5072d14775e21`. Only styles changes again, so the other six formatted images and226 unchanged entries remain applicable. The combined seven-file before/current textual comparison has358 added and363 removed lines, mostly line-layout/indentation effects. There is no new file, module, API, helper or lint suppression.

## Expression and control-flow assessment

### Sentinel arithmetic and real failure channels

All87 replacements are exactly `start.checked_add(1).unwrap_or(usize::MAX)` to `start.saturating_add(1)`. `start` is an existing usize value, evaluated without side effects. Below MAX both yield start+1, at MAX both yield MAX. They continue to supply the same provisional range sentinel to the actual observation/capture machinery. They do not replace fallible coordinate arithmetic, add a new successful endpoint or suppress a pending error. Actual checked size/rebase/count operations and first-pending handling remain unchanged.

Representative formatted sites include packet1 `FORMATTED/crates/rdocx-oxml/src/borders.rs:754`, section/note observations in lower document, property writers in table/RPr/PPr, and Style/default/nested producer boundaries in styles. Inspected the complete machine inventory, not only one example. No unchecked arithmetic or broadened Source allowance results.

### Final-use references and evaluation/drop lifetime

All27 needless-option changes move the same concrete `Option<&mut StylesWriterObservation>`, `Option<&mut StylesLayerObservation>` or projection borrow at its final use instead of creating one more `as_deref_mut` reborrow. There is no custom Deref, owned model transfer, clone, allocation or Drop implementation on these reference options. Caller-owned observations/models remain alive and the same finish/decline/rebase/emitted callbacks receive the same pointee at the same phase. No later use of the moved option exists along those paths.

Checked terminal root/property finishing in all seven files, failed captured-reader completion, projection final position, default wrapper completion and Style scalar success-only emission. Statements that follow may finish the writer or return the original Result, but do not access the moved option. The moves neither publish a failed read nor keep a temporary model alive across units.

The sole `and_then(|_| styles.as_deref_mut())` becomes `and(styles.as_deref_mut())` at packet1 FORMATTED styles line6626. The RHS is now eagerly evaluated even when the existing frame option is None. Its only work is a built-in Option mutable-reference reborrow, with no callback, decoder, model construction, Drop or state mutation. The resulting option and supplied observation are identical, and the following code regains the same borrow normally. This limited evaluation difference has no semantic, IO or lifetime effect in the concrete types.

### Short-circuit chains and mapping union

All21 nested-if changes preserve left-to-right short-circuit order, pattern success and body scope. Inspected `.take()` of an open tab only after the original depth condition, completed-root/name tests, assignment callbacks, metadata first-pending guards, actual selected border supplier and duplicate ordinal retirement. A later predicate or callback is not evaluated when its original enclosing condition failed. Binding scopes remain confined to the same body. No new parser call or callback order is introduced.

The manual styles mapping at packet1 `FORMATTED/crates/rdocx-oxml/src/styles.rs:2149` merges two branches returning the identical `Some(0..original_len)`. Original truth condition is `(A && C) || (B && C)`, current is `(A || B) && C`. A tests the real reader-geometry row, B tests the already bounded row's Run/MAX/parent facts, and C compares a usize Range. All are pure ordinary field reads/comparisons. The row index was already bounded by the enclosing loop and used before either form. The changed cases only avoid redundant pure B/C reads. They cannot change a callback, error, mapping or panic reachability. The checked piece-based fallback is untouched.

## Supplement2 assessment

Three `mut` removals affect only the already final-use Style scalar observation options. They change no call or borrowing target. The additional cfg(test) conditional combines strict and the same Some observation before incrementing the same checked cached-table counter, preserving its old order and overflow expect.

The two test builders initialize exactly bold=Some(true) on CT_RPr and keep_next=Some(true) on CT_PPr with the same single Default construction and all remaining fields unchanged. Moving the literal bool assignment into a concrete struct update introduces no effectful operand or dropped owned prior value. The literal cases, expected vectors, assertions and comparison callbacks are unchanged.

The partial-property matrix's local `PartialGroupCase` is the exact existing tuple shape, with five literal static string references and the same function pointer. It adds no runtime wrapper, generic or public type. All current entries are literal strings, so explicit static lifetime does not select a different case or borrow. Its only purpose is readability of the annotation. Supplement formatter changes only layout of its test-observation chain.

## Six-aspect and evidence applicability

Correctness/contract: no changed policy or supported result difference. Actual selected namespace, full165 callback selection, nested23 projection, complete-unit attempt/read/error/drop, cached-table copy and Native composition retain the prior full assessment. Panics: no new untrusted-input panic, and MAX sentinel/checked failure behavior remains exact. OOXML: no names, values, schema order, raw/opaque custody, Source/fragment policy or one-separator deletion changes. Structure: no new abstraction or duplicate decoder. Tests: all deciding assertions and inputs are unchanged except the two equivalent initializers and type spelling. No weakening or excluded positive is introduced.

The clean full pass2 `aa8a7999461676006683b549ef1429f713a14e46b5666147bdff69db2d257470` and Q1282 affected source assessment `15472717079d93b143784aa8fa783aef6447acae3eab3a0449227001986e4384` apply outside these exact current deltas. Root authored these lint fixes and I remain independent of them. The earlier full HLD/API aspect remains valid because those files and APIs are byte-identical.

Prior actual field301/165, nested23/129 and coextensive/LAST/partial controls retain bounded source-equivalence applicability. The same applies to complete-unit views/read counts/error priority/cleanup and cached-table read/drop controls. Actual Native40's16 fault observations and exact restoration remain historical executions with their independent semantic limits. The transformations preserve the real faulted policies, deciding assertions and control paths, so their accepted sensitivities need no new campaign solely for lint spelling. They are not relabeled as a fresh dc2f source execution. No obsolete guard-only recipe, masked result or new automatic kill is credited.

No genuinely new affected functional case is needed for these equivalent expression/control-flow/type changes. The actual current strict Clippy and formatter gates still must pass on their own new source. Clippy2's subsequent diagnostics and separately running Clippy3 are not assumed successful in this review. No compiler result was read from a changing run. Full suites, allocator/Word/native-oracle, installed, integration and named final riders remain separate pending gates.

Only this assigned report was written. No source, plan, HLD, progress, scratch, compiler, target or runtime operation occurred. End pass3 and return control to Root.
