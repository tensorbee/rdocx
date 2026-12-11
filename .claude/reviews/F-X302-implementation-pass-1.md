# F-X302, whole implementation and public transport, pass1

**Independent reviewer**: Root Codex INT. Actual F302 source and transport author is s96_parallel_readiness. Root did not author this F302 implementation. Root previously authored F303, which already has separate actual independent source reviews. This pass consumes those reviews and audits the bounded dependency composition. It supplies no new independent F303 review.

**Reviewed**: Eight current worker diff files,1758 added and31 removed lines against effective upstream1f0a14f562b93432616abee2fd0f0c5c83199f40. Immutable claim Based4c87502c4edd9b364e60d42a0526e05129c7c3c is preserved. Full implementation, all six default microscope aspects, A302-1 through A302-6, current source applicability and proposed public transport were read. No product or controller was executed during this review.

**Verdict**: 1 defect,0 smells,0 nitpicks. The single defect is an HLD observation-unit overclaim. No product logic, caller routing or public transport finding was identified. Current installed functional execution remains pending, not passed by this review.

## Defects

### D302-D1, HLD calls requested payloads actual returned capacities

`docs/hld/12-testing-strategy.md:4476` says capacity metadata reports actual returned capacity. The fixed eight-slot protocol explicitly includes maximum direct-stream request in slot0 and maximum splice requested payload in slot6. Actual source `crates/rdocx-oxml/src/placeholder.rs:2295` records the computed requested payload, not new_text.capacity(). The authoritative retained F295/F302 work contract REPORT.md:52 separately names both request slots and the actual returned capacity slots.

This matters for any diagnostic consumer interpreting the documented eight-slot result as observed allocation capacity. A request is not a measurement of returned capacity or physical allocation. Correct the HLD to distinguish the stream/splice requests, actual retained/vector capacities and decline bitmask, keeping their exact existing meanings. No counter, test, product signature or budget change is needed. This documentation repair does not invalidate the thirteen unchanged product/control observations or require another product run solely for wording.

## Authenticated custody

The27-member manifest73ca9b50c0e2f5dfb13dd26cd44225817c17c3722c56b40371c057021637b686 and every member length/hash authenticate. Product freezeaed8c1fb1f4a3205305705974b7825936cb349ab3116d82cfd6b11e9c793fd97, current diffdc551d962003ab4cf54e8758fac50779e90280a7e6874357c864d298f259e0da, controller75b47425662c71b79e24cdef3440e8f0df5dd80d5023e428bdb60b7085a29148 and input4c46b9820d7f1afa3d1708ef3c794879e19e28638bf9b4d315c71dc3533db7c7 authenticate. All4624 actual tracked source/resource entries, nine selected tools, external receipt/plan pins and config identities/absences matched. Final reread found no packet or worker-source drift. Only this review file is written.

The actual retained tracked-only stash and fast-forward/apply receipt retain original Base, current upstream ancestry and exact textual previews. F303 source and Native/PPT carrier prefixes are not replaced with an old worker copy. New Python/CLI tests append to the current carrier bytes. The HLD worklist is exactly03/04/10/12, with the one correction above. No delivery ledger or tracker update is included.

## Correctness, panics and OOXML

No additional findings. Actual model admission remains before optional work and the empty needle remains before admission. Shape qualification excludes Field-bearing run content and all paragraph wrapper families before its extra accepted-run walk, so that qualified walk cannot create a hidden Field/source parsing prelude. The successful walk and exact direct paths bind one immutable original UTF8 stream. Range preflight and replay use the same immutable paragraph/walk and deterministic forward cursor. A nonempty match bounds search/index arithmetic. Empty runs advance without changing physical run order. Same-run translated offsets retain earlier replacement lengths, including deletion and Unicode growth. Cross-run or selected rich-owner cases decline before candidate mutation.

Forward replay uses the original actual run-clone/install method and shared byte splice. The original whitespace flag is sticky at each real forward edit. Single-run empty text is retained exactly as in the legacy route. Final all-false cleanup performs no wrapper removal. Stream and walk drop before publication or legacy fallback. The replay expect and unreachable states follow the already checked identical immutable inputs, with no external callback or original model mutation between passes. Model Source, Field and resource authority is not inferred from the stream.

The legacy path remains explicit for infallible paragraph, raw textbox, notes, header/footer and no-context scoped blocks. Actual workspace caller search leaves only Native typed-body replacement as the non-test ordinary helper caller. Checked scoped Field and prepared routes retain their actual separate algorithms. Regex capture/zero-width behavior is unchanged. Native ordered pairs and existing HashMap iteration contracts are unchanged. No raw reconstruction, namespace policy, schema ordering or output behavior is intentionally changed.

The debug ledger is fixed and inactive by default. Its checked additions, pending work and generation handling invalidate incomplete/overflowed observations. The rejected-allocation getter is passive only after end, shares the invalid bit, and retains no owner/source/model or heap history. The successful L+1 allocation is observed before drop. Real failed reserve and reported-capacity refusal remain distinct. Release builds omit the debug API and ledger. New unit controls depending on it have matching debug guards.

## Tests, source applicability and acceptance

No additional findings. Read every added control and all four retained Python/two retained CLI cases, rather than relying on PASS totals. Actual predecessor map-work REDs and fixture/setup failures remain separate. P4 six successful OOXML controls and P5 seven remaining controls form thirteen real unique PASS cases. P5 actual affected check and strict Native/OXML Clippy were successful, with actual child receipts and guards. The production and inline test files are byte-identical to that post-format source. This is bounded evidence applicability, not a claim that thirteen cases were newly run over the current whole tree.

Read the complete four-file upstream F303 source/test delta. Borrowed capture emits the same event synchronously before the next reader advance. OPC retains existing validation/read order and moves each actual expanded payload. Drawing numeric parsing borrows the same first raw value. F303's actual separate independent reviews and local controls remain its source evidence. None changes an F302 named counter loop, range proof, text walk, matcher, whitespace rule or source control. Current public fresh producers remain necessary for composed consumers.

A302-1 has semantic-first miss/positive and Native25/100/250/1000 observations, with named actual map, clone, projection, search and cursor units. It does not claim a whole-call constant or elapsed speed. A302-2 covers forward sticky space, replacement-containing-pattern termination, Unicode, multiple runs and explicit fallback. A302-3 covers raw/wrapper/RPr preservation, count-zero mirrored writes, normal notes, headers and scoped legacy routing. A302-4 covers real model-admission refusal, admitted deep-Field no-op, collapsed publication refusal, invalid text, expected-count rollback and reopened models. A302-5 retains regex capture/zero-width and its legacy work. A302-6 retains unchanged checked paragraph/cell/story providers and the actual selected installed controls. Full union source/resource/schema/typing/package/WASM and original numerical/memory criteria remain pending where not actually run.

The extra-map control consumes real additional data, demonstrates the same assertion rejecting it, and restores the original predicate. The reserve seam reaches actual TryReserveError. L+1 reaches a distinct successful rejected allocation. RAII, actual nested start, passive reads, reset, unfinished work and clearly labelled tampered overflow values distinguish lifecycle from actual event quantities. No tampered value earns work credit.

## Public controller preflight

No findings in this bounded transport scope. Actual execution remains pending. The proposed controller owns a fresh output directory and writes actual PID, argv, wait exit and raw paths before fallible enrichments. It refuses unadmitted overrides and guards source/config/tool/current and retained artifact bytes. Its sole CLI formatter transition is explicit and limited to the owned test file, with before/after source recording. No failed producer falls back to an old executable.

Current CargoJSON producers must supply both exact CLI harness and main, with actual source/profile/path checks, retained bytes and exact selected membership. The ordinary DEV wheel must have the exact fourteen physical names and RECORD rows, nine source payloads and native module. Installation authenticates all eighteen product rows and original wheel payloads, retaining ordinary successful-producer site inventory and interpreter identity. This is a normal functional path, not a special private memory loader or new product Source law. Complete admitted site file membership and runtime input/artifact hashes remain guarded.

The one named post-admission factory binds actual input bytes and PID. Installed pytest checks package/native identity before pytest.main in the same process. Exact five-case JUnit membership, child exit and semantic success are conjunctive. Python output seals before CLI execution. Three configured CLI cases use the emitted actual main through the harness. The Native reference and CLI/Python outputs join by every uncompressed ZIP member without normalization. This is a current cross-consumer reference, not an independent old-kernel baseline. The no-environment invocation is the same unique case in a distinct documented input history, not a fourth unique test. Strict CLI lint remains pending until actual execution.

## Structure and remaining work

No smells or nits. One substantive kernel/cursor and shared byte splice reduce case analysis in the existing file. The concrete closures using the factored admitted installer exist today on the ordinary fallback and existing legacy/regex entry paths. No new trait, crate, module, file, stable Python method, pattern dependency, feature flag or retained cache is introduced. The selected debug Rust diagnostics are the approved concrete API.

Repair D302-D1 in a separate normal author phase, then obtain the affected documentation/source-pin review. No whole microscope confirmation pass is needed for unchanged source aspects. Run the actual reviewed installed cohort after current source/transport pins are frozen and valid. Scoped completion, handoff, integration and all final union gates remain due. No Done, provider completion, issue closure, push, tag, native Office, optimized timing or RSS credit follows from this report.

## End of review

No formatter, compiler, wheel builder, installer, pytest, factory, product parser, serializer, prototype, native app or benchmark executed. No product, controller, plan, progress, previous receipt or canonical record was edited. This strict read-only pass ends after writing this report and returns to the sprint orchestrator.
