# F-X387 Q2179 nested Simple source contract pass 2

Independent changed-contract assessment. Defects: 0. Smells: 0. Nitpicks: 0.
I did not author the program-source proposal, addendum or spelling revision.
My separate Source109 property implementation remains frozen and was not read,
changed or remediated in this review. Prior D1, registered Q2186, is closed at
the contract level only. No implementation or runtime closure follows.

## Authenticated basis

Read the original18601-byte proposal,
bf5642fbe29949b83e5eb0109e7f8a188384d3d5bb8316a874c0612799baf6ec,
the12257-byte addendum,
3c49556866b80bf30772ed051afa7cf628e100fa7e77a7b8bf282bd3ee8a953a,
and the complete prior independent pass1,
ab531168ead1deab87e95ded68a470c4e092d6ababb15f675dcaf344f63f8597.
Also read the original causal handover45d906ec. Read revision2 HANDOVER in full,
9530 bytes,03be69c56007f050a5623b9073a2465ce266bd21ebbb55cc8ac197a69ee295a4,
and authenticated its1783-byte PINS45a8d289. Checked every actual inputs-array
record:7 original,5 addendum and7 revision2 pins.

Revision references below mean
.claude/scratch/F-X387-Q2179-typed-program-spelling-revision2-20261202/HANDOVER.md.
Lower source references use only immutable causal properties.rs fcc22876 and
text.rs064e03fc. Native references use frozen Source108 comparison.FINAL.rs,
4394656 bytes,6ff0fae55738e295e09a41060c324ac99b0c3d241eb2da5733f53adde7121677.
The installed quick-xml0.41.0 attributes.rs source was read as plain pinned text,
117680 bytes,c46448f11d7dba312e6ad2177dc31deab2ce51282e9f1e4069d3b35175c18518.
No dependency function was imported or executed.

## Q2186, exact typed spelling rather than normalized metadata

The prior discrepancy is concrete. The ordinary legacy attribute loop at
properties.rs:4166 and delivered capture at1378 use
decoded_and_normalized_value. The typed Simple helper at text.rs:40364 instead
UTF-8 validates original attribute bytes and calls unescape, retaining raw text
when that unescape fails. SimpleFieldHeader at17595 passes the result to the
instruction classifier without trimming. Reusing the first operation's string
cannot satisfy exact equality with the second for literal attribute whitespace.

Revision2:9 explicitly replaces only simple_program.modeled[0].decoded with
the separately captured typed spelling. Original encoded bytes remain distinct.
The existing generic descriptor shape is reused without another public field.
Its specialized decoded meaning must appear in API/HLD documentation. All
preexisting normalized metadata/model values remain unchanged. This is a new
source observation, not a conversion of the current model into expected source.

The legacy recipe at revision2:15 uses the actual Attribute.value and actual
resolved instruction identity after the old normalized decoder succeeds. Its
UTF-8/unescape/raw-fallback sequence is exactly the existing typed helper's value
operation. The capture recipe at:23 borrows the exact encoded String from the
original callback, whose UTF-8 validation already succeeded, then performs the
same separate unescape/fallback before callback completion. It does not decode
formatted facts or invoke optional_word_attribute as another attribute scan.

Revision2:25 also preserves the helper's prefixed-attribute rule. A lexical
prefix/local instr must resolve to Word in the actual scope. Default element
namespace alone cannot promote an unprefixed instruction attribute. A shadowed
or foreign same-local attribute and a duplicate cannot supply the selected
spelling. These are actual namespace/occurrence checks before program coherence,
not instruction-name matching.

The captured typed spelling must then equal both current instruction.raw and
effective_instruction_text byte for byte. In unchanged imported Fields the
latter returns raw unchanged at text.rs:13657. Its alternate edited branches do
not justify trimming either side here. The separate complete original/prepared
instruction and cached-child association remains required before that comparison.
Changing only whitespace in a held current raw program must fail, even if a
normalized metadata string or instruction name would still agree.

## Error order, retention and work

Revision2:21 correctly keeps old normalized-decoder errors first. The typed
helper's permissive raw fallback cannot turn an old metadata error into success.
An additional UTF-8 mismatch is observer unavailability, with all subsequent old
attribute/XML reads and their error order preserved. Capture retains its old
failure/pending behavior. No new product Result, parser hardening or successful
empty descriptor replaces missing qualification.

The active sidecar moves completed typed spelling and original encoded bytes
into immutable data. Actual original-node/range/current-index associations carry
the same payload through copies. Revision2:31 forbids decoding again at emit,
selecting an equal sibling or regenerating the operand from current Field data.
Whole-node, opening and original-parent coverage remain mandatory. A captured
descriptor has no invented legacy cut, and the old legacy/physical node bank is
not rewritten by this new interpretation.

The additional value operation is deliberately not free. Revision2:33 covers
new UTF-8 validation where performed, unescape scanning, initialized String bytes,
actual capacity, sidecar/path retention, clone/current comparisons and dropped
temporaries. An owned unescape allocation moves once. A borrowed result or raw
fallback needs its actual owned copy. Neither a normalized String's invoice nor
an unperformed unescape allocation substitutes for this work. Reached failure
prefixes and checked overflow remain visible. Observe=false gains no descriptor,
unescape, attribute copy or sidecar backing, and shared ordinary node layouts
remain exact. Fixed local representation cost is disclosed separately from heap.

## Real consumer and unchanged source qualification

The addendum at:7 selects only the actual paired-host facts call at Native49804,
whose existing qualified-control operand is None. A borrowed actual-side host
qualifier lives for this call only. The actual body23851 retains its qualified
controls and program=None. Body29965 and the ordinary paragraph/test callers
likewise pass program=None. Recursive body/paragraph/run/table/row/cell/control
calls forward the real selected operand. No hypothetical Some+Some hook,
destination tags or blanket rejection of a nonexistent combined caller is added.

All program cuts therefore refer to the actual reached legacy emission and its
real batch/fact_base. Unknown Simple nodes have one genuine opaque contribution
at properties.rs:4789, with the reached range at4828. Unvisited descendants get
no cut. Numeric disjoint prefix/replacement/suffix assembly includes the protected
opening, occurrence marker and complete recursively qualified child metadata.
It cannot erase fldData, flags, opaque attributes/raw children, namespace facts
or unclaimed sibling material to permit the program difference.

The original proposal's actual original/prepared bind at Native27463 must still
check full raw/name/arguments/switches, form, cached value and recursive child
cardinality. Existing name/cache-only binding is not evidence for the new
channel. Actual occurrence, role/story/part/hash, complete source/current route,
parent cached-child ordinal and unique bidirectional consumption remain separate
from string coherence. Missing captured occurrence or ambiguous copy is not a
successful program association. Extracting new descriptors before the readonly
bank is consumed does not clone that whole bank or change existing readonly
comparison meaning. Q2171's constructor metadata/core destination remains a
separate consumer and is not rewritten here.

After the one source gate succeeds, Native49833 still brackets the one actual
inner comparison with paired_field_story. Unchanged outer programs take the old
same-form result path, and the real changed DATE/TIME child reaches the existing
checked paired branch at44121. The new qualifier ends before this comparison.
It does not probe the planner, invent an ordinary witness, canonicalize other
no-op comparisons or bypass actual final host publication/source checks.

## Fixed discriminators and compatibility

Revision2:41 through49 independently pins literal TAB/LF/CR to retained typed
code points and normalized space, numeric references to their actual code
points, amp to its unescaped value and literal CRLF to typed CR/LF versus one
normalized space. Pinned attributes.rs:166 through193 specifies the literal
normalization. Its reference-normalization example at1515 through1540 preserves
the referenced CR/LF values. Both legacy and original delivered callbacks must
assert encoded bytes, typed spelling, old normalized value and actual Field raw
separately. These expectations are source-authored, not learned runtime output.

The whitespace cases still require genuine paired cached-child/host input and
complete copied association. Aliases/default-element contexts with prefixed
attributes, shadow/unprefixed/foreign/duplicate negatives, missing or partial
opening, wrong role/part/range/route and identical siblings remain discriminators.
Invalid entities retain old metadata error/pending rather than succeeding from
typed raw fallback. The original plain two-direct-host lifecycle body stays
unchanged, with additional whitespace/reference partners and stale current raw
controls. Healthy positives must run before the later second-slot refusal can
prove receiver/donor/held atomicity.

The two public hidden SourceNode fields still need actual literal/client/API/HLD
migration and final three-host SemVer/F321 treatment. Private source records and
borrowed qualifiers do not waive that public shape or its actual width costs.
No new entrypoint, module, XML reader, source flag, allowance or relaxed equality
is selected by this correction.

## Defects

0. Prior D1/Q2186 is closed by the separately captured exact typed spelling and
its explicit two-producer error/work/transport contract. No source repair or
executed acceptance is claimed.

## Smells

0.

## Nitpicks

0.

## Limits

Only this review file was written. No source, progress, canonical plan, scratch
packet, runtime, compiler, controller, artifact or target was changed or
executed. No live Source109 source, held tree or stopped task was accessed.
Root adoption and implementation review precede actual qualification. The
healthy hosted case, all new spelling/copy controls, property repair, original
controlled matrix, A7, LOCAL/provider and final acceptance remain pending. END.
