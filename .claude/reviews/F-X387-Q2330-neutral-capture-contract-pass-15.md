# F-X387 Q2330 neutral capture contract pass15

Independent affected contract review. Verdict: 0 defects, 0 smells, 0 nitpicks. The promoted substantive core and selected observer protocol provide an explicit same-loop event handback without duplicating capture or changing old wrapper contracts. No source lease or runtime result follows.

## Actual scope and immutable source

Reviewed the final Q2330 section at F-X387-design.md:14323 onward. Current sole canonical1797791B SHA2564caf816d9dd6e4ec798436399aadd40da235f53686be3d8d54a6bf2aca607e05 is exact. This review is limited to its neutral capture bridge, retaining the separately assessed lower-provider, aggregate and factory boundaries.

Used the existing read-first Q2326-PRECODE-READINESS1-20261204/HANDOVER.md and the frozen selected document.F387.rs handoff. The entire raw_xml.rs source, including existing tests, was read from immutable Git blob168b4dba155b1970a07016f252689b38d19ec19a. Its27308B SHA256e603414b12f4ec2eadacd92684b01618cb18c3daa3f675ea55a11f06eaa02a76 matches the actual7H source355 dictionary. No moving source was read or substituted.

## Substantive endpoint and dependency boundary

The approved signature promotes the existing capture_element_in implementation at immutable raw_xml.rs:206. It receives the actual Reader and supplied Start, optional original input/opening data and optional borrowed standard FnMut notification, returning the existing captured bytes and optional copy-range transcript. It is one additive doc-hidden public infrastructure function. It is not a newly created forwarding entrypoint, helper module, custom trait, generic parameter, owned heap callback or Word-specific framework.

Both existing public wrappers retain their signatures and results. Plain capture_element at12 passes None source/observer. Mapped capture_element_with_source_ranges at21 supplies the same original input/opening with observer None. Moving its existing CaptureSourceRanges::begin into the substantive core preserves the same before-output-allocation frontier. No rdocx dependency or type enters oxml-core. The one named selected consumer is the real Word cursor/Field context producer, rather than an imagined second implementer.

The contract explicitly counts this public function beyond the15 lower descriptors and two lower endpoints. It retains HLD03/04/10/12/14, public API inventory, genuine external Rust client and final three-host SemVer/F321 union obligations. Existing public wrapper callability must be exercised alongside the new endpoint. Doc-hidden is not used to avoid those obligations, and no binding export is inferred.

## Attempt, event and old execution order

Immutable raw_xml.rs:229-242 performs its actual read and optional numeric transcript validation, followed by the sole original event dispatch at243-321. Q2330 specifies a selected None notification immediately before each actual read_event_into, with before..before and current output length. It invoices a read attempt even if the old call returns Err. After successful read and existing source-range bookkeeping, Some(&event) receives actual before..after and the still-pre-write output length. No successful event is invented on failure.

The protocol therefore includes the real closing event and any actually reached EOF while preserving the existing depth/write/stop behavior. The supplied opening is not an inner read: the caller observes it once at its actual existing Start handback. No callback replays that opening as another attempted reader operation.

The original match remains authoritative: same-name Start increments depth at245, End writes then stops at260-262 when depth reaches zero, EOF returns the old partial capture at315, read Err returns the old error at316 and buffer clearing retains its original position. The callback cannot return a competing Result, obtain the live Reader through its arguments, alter configuration or create another read. Optional metadata failure only invalidates the observer's own output while keeping reached work. The protocol does not require changing old malformed-input admission or adding XML validation.

No copied event XML or retained event borrow is selected. The existing numeric operand/context records and reference owners are the allowed consumer storage. Ordinary None has no selected notification/event copy or extra dynamic observation. The original output allocation, event writer, tag-name/depth behavior and returned copy ranges remain unchanged. Failure-prefix and zero selected-work controls are mandatory, not assumed passed.

## Source coordinate and transcript composition

The callback's Range<u64> is explicitly the actual Reader logical buffer coordinate range. It is not a claimed original physical-part range. CaptureSourceRanges::begin at50-80 already validates actual input pointer/remainder, opening range, supported configuration and exact zero or UTF-8-signature displacement. record at98-200 validates actual event spelling and copy ranges. Trim policy and normalized End/DocType spelling leave distinct omitted or generated bytes. An expanded-empty or wrong-backing mode can yield no transcript while preserving old captured output.

Frozen document.F387.rs:3588 is the genuine selected Word capture owner. It already qualifies original input/registry and actual reader displacement, calls the one mapped capture, and composes generated gaps plus source_map slices at3623-3631. The approved selected callback must use that existing input/source relation and its genuine mapped pieces. An event's readable local name, bytes or output position alone cannot confer original source coverage.

The old fixed-point fallback at document.F387.rs:3616 remains old behavior if the new transcript is unavailable. It does not upgrade an unqualified observer, fabricate an empty complete tape or erase generated gaps by equality. Current publication_windows and original copy pieces remain separate predicates. Missing/partial/foreign/overflow/unsupported lexical coverage stays unavailable. A no-range successful plain capture is not complete original provenance.

The subsequent rPr parsing remains its existing single captured-input parse through numbering and the actual run-property assignment reader. The core observer supplies reached opaque source events, not replacement member decisions or a whole-child hole. Genuine member assignments still use the separately specified real handbacks and source-map composition. No additional parser or source substring/value matching is selected.

## Work, controls and grant boundary

The old Source transcript remains independently optional. New attempt/event/attribute/operand/retention work belongs to the selected observer and must retain failed prefixes without counter resets or additional allowances. Metadata accounting loss does not replace old Reader/Writer errors. Opening and inner attempts have separate actual custody. None comparisons include both old output/transcript and old Result/reader stopping position.

The required controls cover nested same-name depth, Empty, trim, comments, PI, CDATA, general refs, final close and EOF, BOM, expanded mode, wrong backing and actual read failure. Existing immutable tests at354-598 already characterize several old output/transcript/Result distinctions, but their presence is not a current run. New observer tests must distinguish attempted failed reads from successful events and verify unchanged source transcript and output with None/Some. External API use remains separate from genuine lower/Native source qualification.

Defects: 0. Smells: 0. Nitpicks: 0.

Root must separately grant the added existing raw_xml.rs scope and API exception, obtain the exclusive A writer's before-code ACK, freeze implementation and obtain independent applied review and actual appropriate checks. Existing F358/source/aggregate/factory reconciliation, lower and Native clients, whole42, HLD/resource/provider/LOCAL/final acceptance remain pending. This contract creates no new product file/module/type and no implementation or runtime success.

Only this report was written. No source/canonical/progress/status/runJSON mutation, Cargo, target/executable inspection, process probe, network, cleanup or implementation action occurred. END contract pass15 and return the review lease to Root.
