# F-X386 actual probe Source applicability, pass 2

## Verdict

0 defects, 0 smells, 0 nitpicks in the bounded tests-only Source application. The physical Native file is exactly the reviewed proposal afterimage. This is Source applicability assessment, not F386 design approval, a compiler or formatter result, current public input admission, an observed lifecycle outcome or execution authority.

P denotes `.claude/scratch/S96.1-restart-20261116-1/F386-probe-source-restart1`. T denotes `.claude/scratch/S96.1-restart-20261116-1/F386-probe-work-restart1`. The reviewer authored neither the snippet nor its application. P/HANDOVER was read first. The earlier independently authored snippet report was reread, together with the complete application diff, before/after files, catalogs, provenance, copy implementation and receipts, pins, proposal preservation and format disposition. Only this report was written. No source, packet, plan, progress, status or other report changed. No project/controller/function/import/AST execution, Rust, formatter, Cargo, test, control, target/process probe, cleanup or commit occurred. Held trees were not accessed.

Direct hashes match HANDOVER `14ccf14f91e94dacfa33bbbd8b6b7248d71b735c6ecde03bba85a38411d08876`, manifest `d8cea3f66a4c123d24b3dd42c526d54d45ad4fb2c11fad8a1d1dc334aaf14e42` and actual physical Native file `9938f53f60a5301147cf5d92d641ef944f5385b95c2dfab82ddc378522f93fe1`. Root's separate complete packet/catalog/pin authentication remains required. This review does not substitute an independently executed whole-tree fullstat audit for those custody checks.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Exact application and scope

The full BEFORE/AFTER diff is one 277-line insertion before the complete existing tests module closes. Physical T/crates/rdocx/src/comparison.rs compares byte-for-byte equal to P/AFTER-comparison.rs. Extracting physical lines32969 through33245 yields the exact reviewed insertion SHA256 `d5c17fa0297f7d225633ecd0c061a970cd73de54e80b42173b469cd0778cdfad`. Removing only those lines from the physical file yields the whole original SHA256 `23533230d8bacd4a03cc52dde9ab26fb586d52d0f76c31649a09c09b428b8aa3`. The prefix ending at byte1361260 has32968 newline characters, independently reconciling the original insertion line. These checks establish the claimed exact19338-byte addition and preservation of every original byte, not just selected product functions. See P/HANDOVER.md:15 and P/OWNED-EDIT.json:1.

The existing `#[cfg(test)] mod tests` remains at T/crates/rdocx/src/comparison.rs:25305. The aggregate begins at :32970, its four concrete helpers remain nested within that single test, and the existing module closes at :33246. The original top-level issue434 test follows at :33250. No sibling test or product body was swallowed by the insertion. The original fixture helper remains at :29916. No new module, binary, public API, fixture file, resolver or property normalization was introduced.

P/SOURCE.patch compares exactly equal to the preserved reviewed proposal patch. Proposal before/after fullstat maps also compare equal. BEFORE-TRACKED, COPIED-BEFORE-TRACKED and CANONICAL-AFTER-COPY compare byte-for-byte equal. Complete catalog diffs show only comparison.rs changing hash, length and natural write mtime, with its permission mode preserved. Thus the recorded other5167 tracked files and other357 compiler inputs remain identical. The compiler roster explicitly covers all tracked crates paths plus the three workspace/toolchain inputs, rather than reusing historical file content authority. See P/AFTER-TRACKED.json:30074, P/AFTER-COMPILER.json:1538 and P/COMPILER-ROSTER-CONTRACT.json:1.

## Snapshot and copy provenance

The captured composition is explicitly HEADf82f6031c6292d1a55bc929912fe174ce82e7122 plus five dirty tracked metadata files. Captured status names those paths and the excluded untracked artifacts. The untracked sole F386 draft and earlier review are preserved separately as outside references. There is no claim that this is a clean HEAD export or that subsequent Q155 canonical metadata is inside this frozen snapshot. See P/SNAPSHOT-PROVENANCE.json:1, P/INPUT-PINS.json:63 and P/HANDOVER.md:7.

The full copy implementation reads exact tracked membership, hashes regular files, uses copy2, checks each source/copy pair and rechecks canonical tracked bytes/fullstats and exact HEAD/status/membership across the boundary. Its six direct Git children use communicate/wait, retain separate stdout/stderr and record actual child PIDs and exit codes. It traverses neither target nor held trees. See P/copy-tracked.py:25, :33 and :51. The retained six WAIT records report exit0 and matching before/after stream hashes. COPY-START records the copy process identity. The separate external tool receipt identifies session44764, initial9f9e20, completed36fbb1 and exit0, and explicitly distinguishes external wait evidence from the script's own completion payload. Combined Python output is honestly labeled combined. See P/COPY-TOOL-WAIT.json:2 and :15. No compiler launch is inferred from this copy execution.

## Retained characterization and pending evidence

Because the exact previously assessed insertion and all original fixture/type/API context are retained, the earlier bounded static snippet assessment remains applicable. The six P/F/E-P/E-F/R-absent/R-empty inputs, independent raw/parsed premises, actual borrowed Result before postcall observers, initial-error atomicity, route prerequisites, separate Accept/Reject reopen lifecycles and actual revision collection checks were not changed. See T/crates/rdocx/src/comparison.rs:33081, :33110 and :33240, and `.claude/reviews/F-X386-probe-source-pass-1.md:1`.

That applicability supplies no actual type, borrow, privacy, fixture or public comparison admission result. Optional rustfmt was deliberately not run, preserving exact snippet and original bytes. Format validity is expressly unverified, rather than treated as a passing check. See P/FORMAT-DISPOSITION.json:3 and P/HANDOVER.md:27.

Test exit0 can still mean all six initial comparisons returned Err. The summary retains separate admission counts, actual reached stages and full_feature_acceptance=false. No later causal RED follows from an unreached stage. Serialized packages remain in memory only, with no retained DOCX artifact files or observation of both local intermediate replacement strings. Those custody and observation gaps remain explicit at P/HANDOVER.md:31 and :35. The target remains a literal future destination, and this review did not access it. Root authentication, separate reviewed controller/compiler/runtime/target grants and all full F386 design and acceptance obligations remain pending. Review ends and control returns to INT.
