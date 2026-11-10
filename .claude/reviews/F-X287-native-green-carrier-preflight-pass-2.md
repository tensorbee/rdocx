# F-X287 Native candidate carrier preflight, pass2

**Reviewer**: Codex Root, independent of carrier and implementation author.
**Verdict**: 0 affected carrier/admission defects, 0 smells, 0 nitpicks. Compilation and semantics remain unproved.

Root read the complete v2 controller delta, new operative inputs and report. All frozen members,240 current worker pins,11 external input/receipt pins and tool/config pins matched. The239 unaffected files are byte-identical to the actual attempt1 post-format snapshot. The sole comparison.rs change exactly introduces an explicit &[u8] binding before reading the existing BytesStart pointer. The slice, pointer subtraction, range/namespace guards and rewrite algorithm otherwise remain byte-identical. No fixture, test roster, HLD or contract changed.

Attempt1 actually passed formatting, then its Cargo producer exited101 on E0282 at comparison.rs6049. Outer exit was1, with every actual guard true. No binary was accepted and none of the36 tests or downstream checks ran. Root preserved505 files with verified copy hashes at `.claude/scratch/S96.1-design-inputs/f-x287/native-green-attempt-1`. Neither this setup failure nor the type correction is semantic RED/GREEN evidence.

Successor uses actual ROOT controller `/private/tmp/rdocx-s961-f287-implementation-1/run-native-green-v2.py`, SHA25629f7f446b60da75f7d613671b056805ce703621e0bb394f929a106abc8c3e7df, inputs dc78ec04afd04eb87973202e394f27d00d84e4dda8b1929c58dd37340b38dbf0 and frozen manifest8a13028915610b2d411743120409bfd20a8475008813ef9f1ef6766c7a50e6dd. Its output native-green-2 is fresh and controller syntax parses without execution. Actual owner-format0 is reused with explicit byte applicability and fresh read-only format checking. A scoped Native all-targets check now precedes relinking, so type failure stops earlier.

The successful-producer requirement, exact two actual retained binaries,35+1 collection/runtime membership, raw exit/guard recording and conditional binding check/strict Native Clippy are unchanged from pass1. No stale binary fallback, automatic retry, timing/RSS, public artifact, Word/SDK, full verification or completion is authorized. Root may execute only this exact successor under the scoped compiler seat. All original final debt and failed receipts remain.
