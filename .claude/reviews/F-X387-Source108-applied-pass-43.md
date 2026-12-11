# F-X387 Source108 applied pass 43

Independent bounded applied audit. Defects: 0. Smells: 0. Nitpicks: 0.
I did not author Source107 or Source108. My earlier Q2171 readiness inspection
made no source change and supplies no acceptance evidence for this test repair.

## Basis and exact scope

Read the Source108 HANDOVER first,3350 bytes,
854ebb9283ed9bb0202cea0e584cf88578e72d2bd9d244c8c8e0d74dda9843ed.
Authenticated all27 members of its actual members-array manifest,
11696a3da809ba8c4b4cd0639b6e26fd70abd83c146c5ac63d37f3a6d433b512.
The immutable packet is
.claude/scratch/F-X387-Source108-namespace-test-inference-20261202/.

Read Source107's complete handover and independent applied42,
209c82e4a83a50083f49b13c19446171089089381fc8aaed105f23be2e26ff12.
The Source108 before image equals the complete Source107 final image.
Current frozen comparison.FINAL.rs is4394656 bytes,
6ff0fae55738e295e09a41060c324ac99b0c3d241eb2da5733f53adde7121677.
Source citations below refer to crates/rdocx/src/comparison.rs in that image.

The changed region is only two lines within the existing
f387_paired_host_public_transaction_keeps_later_refusal_atomic test, beginning
at comparison.rs:76934. The final complete test equals its old image with exactly
two redundant `.as_ref()` removals,18 bytes total. Replacing the unique new test
image by the unique old image reconstructs the entire Source107 file byte for
byte. No other token, whitespace or source region changed.

## Namespace predicate and retained assertions

At comparison.rs:77007 and77028, matching
ResolveResult::Bound(Namespace(uri)) already exposes the borrowed namespace byte
slice. Comparing that slice directly with W_NS.as_bytes() preserves the exact
namespace-byte equality predicate while removing the ambiguous generic AsRef
target. The same direct pattern already occurs in the unchanged source at
comparison.rs:4755 and5236. No namespace fallback, alias, local-name admission or
expected namespace value was introduced.

The Start branch still requires a genuine namespace-qualified Word revision,
checks nonnested paragraph placement, counts the two direct pict hosts and
retains its complete stack checks. The Empty branch still rejects actual Word
del/ins Empty events with the same Boolean condition. The final del/ins ordering
and two-pict-per-record assertions at comparison.rs:77043 and77044 remain exact.
Both authored accept/reject comparisons, flags/fldData/opaque assertions and the
precise second-slot refusal plus all three own-object atomic snapshots remain
byte-identical to the independently inspected Source107 test.

## Preservation and failed evidence

The7109-key tracked inventories differ only in comparison.rs bytes. Every mode
is exact. The355-key source inventories likewise differ only in comparison.rs.
CONFIG30, HLD5 and the complete index byte streams are identical. Complete
production, renamed ordinary journal, original whole issue425 and every other
test remain exact by the full-file reconstruction, not an aggregate diff count.

The final progress383140 bytes,
b341ddf674043f73fc23c5d0d18f20a313a69830ffbc6f6d69546862f8df93f9,
is exactly the preserved old progress plus the declared ACK and END append
images. The old prefix was not rewritten. The ACK records only the exact test
repair and retains the unchanged canonical57120265 and registered worker Base.

Authenticated the four declared textual failed-build pins. Root48360 was
personally waited through995286 with outer1. Its real build exit is101,
four E0283 diagnostics point to these two old AsRef expressions, no artifact was
selected and CAT11/BODY2 remain UNRUN. This compile failure is not semantic RED.
The correction is source-supported but remains uncompiled and unrun. Earlier
clean applied42 supplies assertion review, not current compilation or behavior.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Limits

Only this review file was written. No source, progress, canonical plan, scratch
packet, compiler, runtime, controller, artifact or target was changed or
executed. No live writer source, held tree or stopped task was accessed.
Root still needs a current build, exact catalogue and both complete selected
bodies. The controlled-property repair, original whole matrix, LOCAL/provider,
resource and final sprint gates remain separate and pending. END.
