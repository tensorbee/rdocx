# F-X358 paired Simple closing observation contract pass 1

Independent bounded contract assessment. Defects: 0. Smells: 0. Nitpicks: 0. I did not author this proposal or F358 product source. The proposed out-operand can expose the existing actual closing event without changing old selector semantics. This is not adoption, implementation or runtime acceptance.

## Basis

Read the sole canonical tail,1857927 bytes,b1fa7c275d2aee481f607df3178b99e03e26fd195cf6819e59cd99096af6467f, including Proposed paired Simple closing observation closure at .claude/plans/F-X358-design.md:10359. The section is explicitly proposed and not adopted. Read the actual relevant source from immutable .claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT9/SOURCE/ only. No live writer source was inspected.

Source citations below use crates/rdocx-oxml/src/text.rs and document.rs at that exact checkpoint9 image.

## Actual event and coordinate closure

The fallback simple_result_ownership at text.rs:20081 already reads the complete supplied raw capture from offset0. It keeps before from buffer_position before each existing event. Its existing Event::End branch at20166 pops the existing contexts stack, assigns end=before and breaks only when that old stack is empty. Publishing before..the existing post-event buffer_position at that same successful boundary observes the complete actual closing event. It does not derive its size from a lexical tag, search for matching bytes or introduce another read.

The existing EOF branch at20173 breaks without observing an End and retains the old returned ordered/start..end pair. Leaving an initially None closing slot unchanged on this path preserves that exact old semantic result without manufacturing physical closure. Earlier namespace/parser errors retain priority. A selected factual consumer must reject an absent closing observation for a paired physical row after preserving old semantic results and reached work. The helper must not turn EOF into a new parser error or make the missing observation a successful closing range.

For the prepared path, SimpleSelectorOccurrence at document.rs:4076 stores whole in original capture-input coordinates and result relative to that owner's opening start. The real Event::End assembly at6434 constructs whole=owner_start..actual post-End buffer_position and result.end=actual closing start minus owner_start. Consequently result.end..whole.len() is precisely the closing range relative to the retained whole capture. It is not result.end..whole.end, which would mix relative and input coordinates.

ControlSourceCursor::simple_selector at document.rs:4936 already requires selector readiness, unchanged_capture_range, the opening-based occurrence lookup and exact fact.whole==span. unchanged_capture_range at4891 establishes the actual reader/input origin, checked capture coordinates and unchanged bytes for that producer's supplied capture. Publishing only after those existing gates preserves rejection behavior. The relative closing range then uses the same selected capture origin for checked outer coordinate transport. A wrong reader, changed capture, wrong whole extent or unavailable selector must not populate the caller's initially None slot before declining reuse.

The prepared fact exists only after the actual existing End fold completes at document.rs:6434. No prepared EOF or Empty owner creates such a paired End fact. The fallback's raw-relative range and the prepared capture-relative range therefore have the same coordinate convention on genuine paired unchanged input, including nonzero enclosing paragraph/input origins.

## Unchanged selectors and callers

The proposed trailing Option<&mut Option<Range<usize>>> is private, borrowed and output-only. It leaves both old return pairs and error/Option results unchanged. The selected factual caller owns an initially None slot. Ordinary callers pass None, including existing test/reuse callers. No public signature, Source role, map, allowance or retained authority is created by the range.

The text fallback caller at19139 and prepared selector caller at31201 retain their existing selection/fallback ordering. A failed prepared reuse may still take the old actual fallback path, but cannot invent a close from its failed prepared lookup. Capturing the existing fallback End is not a new parser pass. No ordinary call is rerouted solely to obtain a factual observation.

The existing leading fldData selector advances the cache start separately at text.rs:20119 and20146. The new closing range does not change those bounds. Full physical interior still begins at the actual opening end, while the selected cache may begin after leading fldData. Keep those distinct. The actual Empty Simple path returns through parse_empty_simple_field at text.rs:19123 and has no paired End to expose.

The proposal preserves all three actual result constructor branches and the old successful registration frontier. The observed range alone does not qualify their complete physical/logical row, actual namespace/source transport or current-state relation. Those existing requirements remain independent.

## Required implementation discriminators

The affected implementation should retain the same None/Some old return and error controls, with an actual paired close under fallback and prepared reuse, a genuine nonzero capture origin, leading fldData versus full interior, Empty Simple, existing EOF fallback and earlier malformed/namespace error. Rejected prepared operands must leave the initialized slot None. No guessed closing-tag length, raw rescan, added EOF closure, favorable Source flag or duplicate parser is justified by this contract.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Limits

Only this review file was written. No source, plan, progress, scratch evidence, compiler, runtime, controller, artifact, target, stopped task or held tree was changed or executed. Root must explicitly adopt the proposed section before affected helper edits. A clean bounded contract result does not supply compilation, body execution, complete Simple routing or provider/final acceptance. END.
