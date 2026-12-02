# F-X387, Source95 applied microscope, pass 30

**Reviewed**: Frozen Source95 worker diff, six existing Rust files and five HLD files, 1,673 added and 670 removed lines. The separately selected external lower client adds one called scenario while preserving its four historical scenarios. This is an independent static implementation review, with no source changes, compiler, runtime, target access or qualification credit.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. Q2096 and the genuine populated mapping fixture are satisfactory. Q2094 remains incomplete at the two buffered XML walkers.

## Source and contract authentication

The actual 126-member Source95 manifest authenticates in full, SHA-256 `e2fb72b62a27704fa0a06223f9ab6460e382ab2613b69debe1eab6e0c236ca79`. All 7,109 actual worker tracked-file byte, hash and mode identities match its AFTER inventory. Comparing BEFORE and AFTER yields exactly the six Rust and five HLD files listed by the author. All 30 configuration pins match actual worker files. The sealed index before/after bytes are identical and there are no tracked mode changes.

The reviewed comparison source is 4,221,377 bytes, SHA-256 `77954f0f32c0bb015eba00bd102857485bd18c322de0efe744169543c3c82069`. Lower document is `0878e30afcc355512b94af95936d91b60f8e072bd84c7080482d4904b4bbbed6`. Source93 lower text remains exactly 2,825,901 bytes, `064e03fcbd2d32dee65de7c8f98015abad21d40a10f6cd68c7a0d09e7ad72ae7`. The work carrier itself has no source change.

The operative contract is the sole F387 design plan, including Q2094 actual work transport, Q2095 genuine fixture nonvacuity, Q2096 position/fact distinction, Source95 adoption and selected successor external-client obligations. Changed-contract pass 2 is independent of this implementation author. The existing public closer signature exception is expressly adopted, rather than inferred from the patch.

## Defects

### D1, both buffered walkers omit actual owned XML buffer copies

`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:5082`
`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:5086`
`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:5119`
`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:49056`
`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:49060`
`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:49104`

Both `direct_element_spans` and `direct_word_element_spans_in_scope` use the buffered quick-xml API with an actual caller-owned `Vec<u8>`. The new instrumentation records the buffer capacity growth and successful event visits, then clears the buffer. It never adds the XML bytes actually copied into that buffer to `fact_copy_bytes`. The error arms similarly retain only buffer capacity, so any actual copied partial prefix returned in the buffer before a read error is omitted too.

This is a concrete owned buffer copy, distinct from unobservable resolver allocation or hidden character comparisons. The worker Cargo.lock pins quick-xml 0.41.0 at `../rdocx-s961-f-x387-codex/Cargo.lock:1453`. Its inspected dependency source `quick-xml-0.41.0/src/reader/buffered_reader.rs:338` implements the buffered source for `R: BufRead`. `buffered_reader.rs:391` routes `read_event_into` into it, and `reader/ns_reader.rs:251` routes `read_resolved_event_into` into the same buffered event implementation. For an ordinary text event, `buffered_reader.rs:80` performs `buf.extend_from_slice(&available[..i])`. That copying occurs for literal result text such as `value` in the current inventory fixture at `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:49455`. Its buffer contents are exposed to the caller before the clear. The inspected dependency file hashes are `a99ad991c5c2dcf748e30ae68c7b4f3deea5dc8cd291bf0e0c09216a5eb0e9ab` for buffered_reader.rs and `7ab687c3e93b896554f5754bd7c76042664f01d23cbfacb99605725c7ecc4a35` for ns_reader.rs.

Inventory actually reaches these walkers with the shared Some work carrier. `result_facts` calls the first at `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:42974`, and Simple data discovery calls the second with metadata capture None and work Some at `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:43030`. Neither an outer source-wrapper copy nor one event visit includes this second copy into the parsing buffer. Reused capacity does not eliminate it. Consequently the final merged readonly copy work understates real inventory work even for a successful valid carrier. The two places are the same fault class, reported once.

Recommendation: account the actual caller-observable buffer bytes created by each existing read at that read, including any observable failed prefix, using checked existing work units before clearing or propagating the saved Result. Preserve event/error order and the independent metadata operand. Do not substitute consumed input length, replay a read, or estimate hidden library work. Add a discriminating source-derived check for these buffer copies, including a reused-capacity text read and an actual partial-copy failure if the chosen buffered read produces one. The current Native test only requires aggregate copies greater than source length at `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:49466`, which the already counted wrapper/result copies satisfy without measuring either XML buffer.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Checks with no additional findings

- Correctness and contract: each top-level inventory saves its Result, merges one actual work carrier, and only then propagates the result. Original failure prevents current inventory execution. The ordinary path preserves old error values and ordering. The candidate path retains its prior generic refusal. Nested helper reborrows do not separately merge work.
- Q2096: the helper inserts a None display-vector position only when the actual mapping is populated, preserves every old Some fact index and None, and keeps unavailable capture unavailable. The other three real atom-index families still use checked increments. The transformation remains staged on the actual-derived clone before strict comparison and target installation.
- Q2095 tests: the independently authored Complex carrier produces real readonly facts and a genuine Some mapping before transformation. Its before/after consumer lookup selects the same EmptyRun/Properties fact at the shifted position. A separate real Simple/control fixture proves nonempty provenance, control and property families and explicitly unavailable readonly capture. No successful fact receipt is manually populated.
- Strict semantic and OOXML boundaries: `field_guard_display_eq` is byte-exact. `qualify_display` changes only its two required None operand migrations. The original complete issue425 selector, independent literal Complex reference and all original owner, namespace, selection, mode, destination and nested cases retain their substance. Ordinary fldData protection and actual source inventories remain deciding. No Source role, source authority, allowance or global Eq relaxation is introduced.
- Lower namespace closure: work is independent of metadata capture and survives the lower Result error mapping. Actual declaration prefix/URI ownership, explicit intern bucket visits, output append bytes and exposed capacities are recorded in the existing carrier. None callers preserve the prior byte and error logic. The literal lower test derives root, binding, append and copy expectations from actual operations and retains failed-attribute prefix and overflow controls.
- Structure and migration: changes are confined to existing files. The private formatter owns the actual single Debug temporary and measures real formatter writes without replay. Native building_block contains only its two mechanical None migrations. Existing field/template and other ordinary namespace callers gain None. The public signature and its source compatibility consequence are explicitly documented in HLD 10 and retained for final SemVer/F-X321 disposition.
- External client: its four-member manifest authenticates. Removing only the new called namespace scenario and its main invocation recovers the historical source exactly. The added scenario genuinely calls public None and Some variants and uses returned bytes and work after the mutable borrow. This is source preparation, not compiled evidence.

## Remaining qualification

No tests were executed by this review. No historical GREEN, metadata success, formatted source, manifest or author exit is treated as current runtime evidence. The changed shared lower document invalidates applicability of historical lower-body results to that closure. Current lower regression qualification, new lower and Native work controls, complete original conversion selectors, all applicable Native riders, maintained-client compilation against the actually qualified lower artifact and final strict three-host SemVer/F-X321 obligations remain with INT after remediation and a genuinely clean applied pass. This review grants no gate waiver, release or source execution authority.
