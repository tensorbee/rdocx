# F-X306 image identity fallback contract review, affected pass2

Independent reviewer: Codex Root. Actual successor author:
scope_successor_design_review. Root selected the investigation and requested
an exact fallback repair, but did not author the detailed successor. This is
an affected source-contract audit, not implementation or design adoption.

## Verdict and custody

Zero defects, zero smells, zero nits in the affected successor. D306-I1 is
closed as a source contract. Preserve the original actual pass1 one-defect
review and all pending implementation/final evidence.

Reviewed `/private/tmp/s961-f306-finite-whole-contract-preparation-2`, REPORT
SHA256 `f9a85d9e9245dec1f30bcb8fc79fdf2aae3c022287887195d98528cfd24d6d00`
and MANIFEST SHA256
`4ebfb632838264dad38f5d068343bcb1bc33eb6f735f1cf9b3ee3268eedd875b`.
All15 members and24 current pins match. The exact report difference equals
D306_I1_ONLY.patch SHA256
`9e901d3bbb1c7142750aa84748f35b6353a27aeb8bfdae3e75046c78fc061259`.
The preserved predecessor and actual review1 remain exact. Older F301/F286/
F305 design metadata changes are explicitly recorded in APPLICABILITY.json.
No product input changed. No compiler, parser, decoder, test, render, count,
Native observation or measurement ran in this audit.

## D306-I1 closure

At successor REPORT.md:69, every successful existing image_entries entry now
owns its complete encoded Arc, MIME and actual selected route independently
of bucket acceleration. At :75, Some means a COMPLETE index over all published
successful entries. None searches ALL real entry keys in first-success order,
using the same MIME/route/full-byte predicate. It can therefore find the first
actual XObject and optional SMask even after optional metadata decline.

At REPORT.md:77, a failed bucket enrollment discards the whole partial index.
The next occurrence cannot treat an absent bucket as an identity miss. Only a
complete exact search miss reaches the ordinary decoder or F301 memo. No new
ref, duplicate successful entry, SMask or repeated decoder call is introduced
just to install acceleration. The original actual occurrence collector at
crates/oxml-pdf/src/writer.rs:525 and image_map assignment at :554 support this
entry-index mapping. Existing owned ImageEntry construction at :549 is the
substantive key lifetime boundary. Short public walk loans do not escape.

The mandatory successful key is actual writer ownership, with real Arc/MIME
allocation and ordinary allocation policy. It is not optional admission that
can waive the selected output multiplicity. Linear fallback can be slower and
must count real candidates/comparisons, as REPORT.md:79 requires. No new cap,
public API, earlier user error, pointer-only identity or universal OOM byte
claim is added. Different route/MIME/bytes remain different identities, and
invalid decode still creates no successful key.

REPORT.md:117 adds the decisive affected case: force enrollment decline after
a successful entry, interleave another identity, repeat the first, then compare
complete PDF, placements, first owner and XObject/SMask multiplicity against
acceleration-enabled execution. Actual linear work and no enrollment decode
are asserted after semantics. This distinguishes the original faulty fallback
from a fake index-disable test that simply avoids repeated sources.

## Preserved scope and limits

No new defect, smell or nit is found in the changed correctness, lifetime,
error, resource or proving-case clauses. Unchanged dense names/duplicate refs,
deterministic engine lifecycle, final font remap and PNG predictor mechanisms
retain their original pass1 bounded review, without new confirmation credit.
Actual source/type checks, meaningful semantic/work controls, complete output
and error proof, implementation microscope, F300 actual provider, precise F286
owner/omission/census and all original full numerical/oracle/hash/pixel/package/
WASM/typing/calibration/history/RSS gates remain pending. No known F286 failure
is repaired by this source audit.

The review phase ends with this file. No remediation or canonical adoption
occurred inside the pass.
