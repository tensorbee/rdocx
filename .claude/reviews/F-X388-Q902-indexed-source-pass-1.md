# F-X388 Q902 indexed differential source pass 1

## Result

**1 defect, 0 smells, 0 nitpicks.** This is an affected review of the proposed Q902 diagnostic and epoch protocol. It is not a full microscope confirmation or an execution result. Q902 remains open.

No source, test, plan or evidence was changed. No Cargo, helper, controller, executable or source swap was run. Live product files and target paths were not inspected.

## Reviewed inputs

Read HANDOVER first in the active F388 worker's immutable `.claude/scratch/F-X388-Q902-indexed-preparation-20261125`. Manifest SHA-256 `2b19705858fb537c702405a7f6cdd00dab93efd85fd1a08929a7e4d032f13494` and all thirteen ordinary members authenticated. The complete public test, scope account, protocol and source equations were reviewed.

TAIL SHA-256 is `7134604a0a31dcf0688fae62d7966f3124a21d4d1d8ba766c23fcee0113d7997`. All six full Base/current source images match the declared hashes and the earlier full-working freeze. Both complete WITH-TAIL comparison images contain exactly that identical insertion. Removing it reproduces each original comparison image byte for byte. The test is inside the existing comparison tests module in both epochs. No new shipping file, module or public surface is proposed.

## Defects

### D1. Digest Array is formatted with unsupported LowerHex

**Citations:** `F-X388-Q902-indexed-preparation-20261125/TAIL.rs.txt:14`, `Cargo.lock:1992`, `.claude/plans/F-X386-design.md:530`, frozen `CURRENT-comparison.rs.txt:10027`.

The new hash closure uses `format!("{:x}", Sha256::digest(bytes))`. The pinned sha2 dependency is0.11.0. The digest Array's missing LowerHex implementation is already established by the actual Q842 diagnostic compile failure recorded in the canonical F386 plan. The existing comparison source instead formats individual digest bytes as lowercase hex. The new closure repeats the rejected Array formatting, so the proposed test cannot reach input capture or either differential epoch as written.

This is a source/type finding. No new compiler failure is claimed from this review, and no historical failed diagnostic is relabelled as a current Q902 run.

**Recommendation:** replace only this closure's digest formatting with the existing byte-iteration lowercase-hex spelling. Preserve the exact digest input and 64-character lowercase hash meaning. Regenerate both identical-tail images and their equations in a separate successor packet while preserving the original seal. No new dependency, helper, input or assertion is needed.

## Smells

0 findings.

## Nitpicks

0 findings.

## Other source and protocol assessment

The proposed function uses public Document and OpcPackage operations. It does not invoke private source correlation, manufacture Source authority or reconstruct the old comparison function. The source-graft location and public imports are consistent in both complete images. The two known product epochs and identical test remove differences in diagnostic implementation as an explanation for any observed output delta.

The actual literal success fixture gives both cells equal paragraph counts and pairwise kinds. Its first cell contains the retained opaque child/comment plus Old/New and End, and the second retains x. The separate late-error fixture keeps the first cell indexed and changes only the second cell's raw payload. Its exact expected cell1 refusal therefore avoids comparing a deliberately changed new-domain cell0 frontier with the old one.

The Base role requires an absent input directory, exports four actually admitted serialized ZIPs and records their sizes/hashes. The current role reads those four files, independently admits them and requires identities equal to the Base record before comparison. It generates no replacement current inputs. The same default public compare call, author and timestamp are used in both epochs.

The candidate captures complete pending, accepted and rejected archives, every ZIP entry's name, order, size, hash and payload, actual diagnostic representation, revision and resolution counts, and both exact error representations with complete public serialization atomicity. The current role compares summaries and full archive bytes, then full entry payload bytes. Its resolved literal checks, raw retention and reopened revision emptiness prevent accepting merely equal but ineffective output. A mismatch remains a failed differential, not permission to change expected bytes or immutable49.

The protocol correctly requires a single exclusive same-tree lane, a frozen full source8/product-and-Cargo diff, actual source hashes before each epoch, successful CHECK before build, a fresh compiler-reported artifact and positive exact catalogue before each body. Source/Cargo correspondence beyond the supplied three-file images remains an actual prelaunch check, not an observation already performed by this proposal. Owned children must end or be terminated and waited before restoration. Every failure or interruption requires current3 restoration, graft removal and exact current8 verification. The HLD identities stay current in both product epochs and are not compiled behavior.

Correcting D1 would make this a coherent bounded source proposal for the missing A1 observation. It would not prove that the experiment compiled, that inputs were exported, that old/current outputs match or that Q902 is closed. Actual fail-fast source/build/catalogue/body/input/output/restoration receipts and an affected evidence review remain required. All other full microscope, scoped and final obligations stay unchanged.

END.
