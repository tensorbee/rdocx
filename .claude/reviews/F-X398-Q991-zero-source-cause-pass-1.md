# F-X398 Q991 revision-only zero source assessment, pass 1

Verdict: 1 existing defect Q991, 0 smells, 0 nitpicks. This is a bounded cause assessment, not a patch, fixture-only classification or zero-stage success.

## Actual evidence and frontier

Authenticated all21 ordinary members of active398 F-X398-Q990-runtime1-20261125, MANIFEST SHA-256 `fe5864df064825bc5f711957094a7e0b864724c1a155d4029057b02a06af7a42`. Independently verified live candidate10, including comparison `e2ddcc5ede7451b4ba51dfcbeec0469a0914f87f74426fa75212cca21bf05f7a`. SOURCE-PINS names the earlier696 beforeimage, while CANDIDATE-PINS names this actual live source. Actual BODY.stderr:3 through:6 records shared insertion/deletion5logical3physical and split insertion/deletion1logical5physical with real two-root receipts. The next panic at BODY.stderr:8 identifies source-frame registration. No process or executable was queried.

The actual fixture at active398 `crates/rdocx/src/comparison.rs:27810` is a hyperlink containing a prior deletion and no ordinary typed runs, followed by an independent tail. Its preceding assertions at:27814 establish one ordinary run, one descriptor at0..0, preserved_raw_before present, one canonical revision and accepted text tail. Helper frame.paragraph at:27610 fails before preparation:27626, zero capture, publisher receipt, finish or restoration. Later public held/raw controls remain unvisited.

## D1, existing Q991: distinct raw-owner encodings are conflated

The lower parser marks a hyperlink index with HYPERLINK_REVISION_FLAG at `crates/rdocx-oxml/src/text.rs:11542`. The hidden public decoder at:11547 distinguishes that slot encoding. Actual hyperlink parsing at:21818 stores run boundary, flagged hyperlink index and canonical revision. That tuple's second member is not a paragraph raw ordinal.

For a hyperlink without typed runs, text.rs:21790 assigns preserved_raw_before to its actual paragraph raw slot, and:21825 retains the WHOLE hyperlink in paragraph.extra_xml. HyperlinkSpan documentation at:11494 and:11497 distinguishes child raw metadata from this parent raw slot. Existing revision removal branches on hyperlink_revision_index at:19598, confirming this is an established lower representation contract.

SourceSnapshots::paragraph at comparison.rs:11691 ignores that distinction, filters paragraph.extra_xml at the revision boundary and calls nth(raw_before). The flagged hyperlink index therefore fails at:11699. This is a concrete consumer mismatch, not evidence that parsing lost the source. Substituting the whole hyperlink raw as the revision wrapper would also be wrong: revision_result expects the revision root and its own scope/inner-content boundary at:11340.

## Smallest closure for this actual deletion

SourceSnapshots::revision_result at comparison.rs:11330 returns Ok immediately for every kind except Insertion and MoveTo. Only those useful accepted-result kinds proceed through content_paragraph, actual namespace closure, owner-path inheritance, result_origins and recursive registration at:11337 through:11350. The actual zero fixture is Deletion. Its raw bytes are never used by that function, but the caller currently performs a fallible lookup before reaching the no-op.

Recommend separately proposing dispatch of those existing no-result kinds before raw lookup in the paragraph revision loop. The condition must exactly match the callee's current applicability, keep original ordinals for useful entries and retain their raw validation/recursive registration. For this actual Deletion it creates no owner, source, path, raw slot or synthetic result. Real paragraph/root registration remains intact. This is a bounded product consumer closure, not permission to bypass frame.paragraph in the test or turn the positive into an expected error.

Error priority changes only for kinds already ignored by revision_result: irrelevant missing raw can no longer preempt its existing successful no-op. Do not skip all hyperlink revisions, ignore errors for useful accepted results, fabricate an ordinary slot, mutate canonical tuples or copy an old subtree into a new owner. Preserve exact source occurrence, namespace, descriptor, grouping and receipt guards.

The source proves the same caller currently lacks tagged raw selection for hyperlink Insertion/MoveTo as well. This assessment has no actual admitted insertion caller or runtime that reaches that useful path. SourceSnapshots::body at comparison.rs:11360 skips held owners, while this fixture directly invokes private registration. Therefore no separate supported public insertion defect or new mandatory positive is inferred here. If a genuine admitted caller is demonstrated, record its concrete owning revision occurrence and scope before selecting a repair. The actual whole hyperlink raw must never be passed as revision raw. This limit does not claim the broader owner selection is repaired by no-op dispatch.

## Required zero success and separate public refusal

The private positive remains exact at comparison.rs:27826: one actual tail group, one zero-width descriptor, no typed physical members and a positive actual receipt/output extent for each direction. It must be reached and passed through the unchanged helper and actual finish/restoration. None of that credit follows from this assessment.

Public refusal is separate. The later check at comparison.rs:27840 requires comparison to refuse an existing tracked revision and preserve model, package and held access. Moving irrelevant snapshot lookup does not authorize public Whole admission. ordinary_whole_owner at:19871 and capture's real source/result-owner checks remain necessary. A private fixture frame grants no new Source permission.

Propose and independently review an exact bounded dispatch diff and inverse before another unchanged groups run. Preserve the actual failure and source epochs. Zero, public held/raw, current edits, lifecycle, mutation, scoped, microscope and final gates remain pending. Smells: 0. Nitpicks: 0. End of this review pass. No source, progress, runtime, Cargo, process or executable operation was performed.
