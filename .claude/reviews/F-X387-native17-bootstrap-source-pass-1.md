# F-X387, Native17 bootstrap source, pass 1

**Reviewed**: Independent full source assessment of the frozen Native17 partial bootstrap and nine direct UNIT packet. All four operative programs, 2,645 lines and 170,380 bytes, were read in full. Current metadata, templates, schedules, Source8 entry bindings, complete source directions and whole predecessor preservation were assessed.
**Verdict**: 1 defect, 1 smell, 0 nitpicks. This is a source-only assessment, with no runtime or product approval.
**Independence**: The reviewer did not author the current four programs, Native6, Native15, the Root dispositions or any current authority. The reviewer made no candidate source changes and executed no candidate code.

## Frozen scope and authentication

The reviewed packet is `/private/tmp/s961-f387-characterization-controls-proposal17`. Its manifest SHA-256 is `afc9c9056ca773649cfacc8430bd991e1772ded336a7c20769e876793e79284b`. Read-only byte and physical metadata checks independently matched all 1,939 payload files, 70,711,319 payload bytes and 109 root-inclusive directories. The manifest excludes itself. Its root times are explicitly historical pre-seal observations, requiring a fresh Root observation before actual authority. No exception to other directory or file fields follows from that declaration.

| Operative program | Bytes | Lines | SHA-256 |
|---|---:|---:|---|
| native_monitor.py | 133541 | 1885 | a5a1af0f59a61ba670e369094adad40d6b2ec2e2b3c7f461c6c27bcdd4822eba |
| case_carrier.py | 23126 | 437 | 824ccc9b65fadccc8e3db9fd00fe3da4bdf970a18cc3fb352c4c1258a38d2e9f |
| ordinary_child.py | 3945 | 99 | a81c46cacaff040e0c64b700d9675d0d51d1eceb0550bd0f2aa9fbf345c403ff |
| run_controls.py | 9768 | 224 | 9f3ba3e78289d1ab55d5f571d1cc22d4b05e2beae783752eecc570abd3b41b8d |

All 97 current nonnull path/row references matched their actual files. All 19 complete before/after pairs matched their 38 complete forward/inverse directions. Each of the five declared monitor fragments occurs literally once in the assembled monitor. No candidate parse, AST, compilation, import, function call, fixture, control, probe or process execution was used to establish these source facts.

Whole preservation checks matched the complete original and copied memberships and full physical rows for Native16, 1,880 files and 108 directories, and caller3, 7,855 files and 484 directories. Every copied file retained the recorded bytes, full mode and mtime with a distinct inode. Native17's monitor and ordinary child are declared ports of complete Native15 source. Their complete transformations were inspected, without converting predecessor evidence into current qualification.

The selected partial scope follows the actual Root dispositions with SHA-256 prefixes `2eafda2e` and `bda145e7`. All four programs and prospective templates use the same selected RUN, `/private/tmp/s961-f387-native-bootstrap-run1`. Actual future authority, identity, receipt, syntax and result fields remain null or false. Caller4 has preservation and a preparation handover only. A genuine different source report must precede its construction, rather than a circular self-review pin.

## Defects

### D1, live packet guards omit directory authentication and the monitor omits physical file rows

Primary citations:

- `/private/tmp/s961-f387-characterization-controls-proposal17/native_monitor.py:666`
- `/private/tmp/s961-f387-characterization-controls-proposal17/native_monitor.py:669`
- `/private/tmp/s961-f387-characterization-controls-proposal17/case_carrier.py:195`
- `/private/tmp/s961-f387-characterization-controls-proposal17/run_controls.py:191`

Severity: defect in the current whole-packet authentication predicate. This is a source counterexample, not an executed adverse control.

Each `authenticated_packet` loads only `MANIFEST.members`, enumerates regular files and compares only their names. None consumes `MANIFEST.directories`. Consequently, adding an ordinary empty nested directory leaves the computed file set unchanged and passes the predicate. Removing a declared empty directory likewise leaves that set unchanged. A declared directory with a changed physical row also passes if it remains a nonsymlink directory. Calling `identity` merely compares the current path with its newly opened descriptor, without comparing that observation to the frozen directory row.

The monitor additionally checks file hash, size and permission bits only at lines 669 to 673. Replacing a member with identical bytes and permission bits but a different inode or ctime passes this guard. So does an otherwise unchanged member with a different link count. The carrier and dispatcher already compare full file rows and require one link, making the monitor's omission observable in the source rather than an intentional uniform reduced schema.

The operative contract is explicit at `/private/tmp/s961-f387-characterization-controls-proposal17/HANDOVER.md:11`: the direct entry would authenticate complete current packets. The existing predicates themselves label their refusal as complete packet membership drift. The preserved invariant also appears as L06 and L07 in `/private/tmp/s961-f387-characterization-controls-proposal17/SOURCE17-CONTRACT.json:194` and `:200`, requiring regular and empty-directory membership and physical row refusals. Those caller sensitivities remain missing, and this review does not claim they passed. Their missing trusted initial entry does not make the live predicates correct. The carrier invokes these guards before compilation at `case_carrier.py:399` and before each case and final publication at `:415` and `:425`. Directory drift occurring after a future initial check therefore remains admitted by the operative rechecks.

Repair the physical packet invariant across all three current consumers in a preserved successor. Require the complete declared file and directory memberships and applicable full physical rows, with only the explicitly justified pre-seal root timestamp treatment. Preserve actual first/later error custody, descriptor ownership and failure semantics. Do not replace the missing comparisons with a broad directory-field waiver or treat file counts as a directory census. Exact same-byte file substitution, extra/missing empty-directory and directory-row controls need later genuine qualification. Frozen Source8 remains unchanged by this finding and no application readiness contract is approved here.

## Smells

### S1, current bootstrap inventory names functions that do not exist in Native17

Primary citations:

- `/private/tmp/s961-f387-characterization-controls-proposal17/BOOTSTRAP-CONTROLS17.json:236`
- `/private/tmp/s961-f387-characterization-controls-proposal17/BOOTSTRAP-CONTROLS17.json:362`

Severity: smell in the current callable inventory.

The B11 to B17 rows name `native11_fault_unit` as their `actual_callable`. The B18 to B21 rows name `native12_occurrence_unit`. Neither is defined in the operative program. The actual definitions are `native17_fault_unit` at `/private/tmp/s961-f387-characterization-controls-proposal17/native_monitor.py:860` and `native17_occurrence_unit` at `:758`.

A reader following a current B11 or B18 `actual_callable` cannot locate the declared entry in the authenticated current source. Correct the current inventory in the normal successor author phase, retaining the whole previous packet and actual predecessor names as history. This finding does not rename the deliberately stable `H02-Source6-wrapper-hold` ID or alter the preserved original20 case objects. Those are distinct from fields claiming to identify the current callable.

## Nitpicks

0 nitpicks.

## Other source assessment

The complete worker error mechanisms preserve an actual first object and saved origin, later occurrence records and explicit propagation separately. The source retains strict unavailable-observer and unknown-resource holds, finite rich/minimal publication attempts, no retry after a partial diagnostic prefix, and explicit same-object occurrence companions. A known fixture cleanup does not erase the failed target or convert its containment into production release. ParentMonitor and its original Q238 resource/deadline behavior remain a distinct preserved scope.

The new direct carrier caches whole authenticated Source8 programs and the current monitor with truthful physical filenames and nonmain namespaces. Its subject functions are the actual Source8 `classify`, `write_exclusive` and `record`. The reviewed routes do not replace Source8 production functions, call production main or rebind TREE, TARGET, ROOT_AUTH, RUN, CONFIG_PARENTS or TOOLS. There is no active synthetic383 production-main substitute.

The four C1 controls use an explicit synthetic 34-frame baseline, retaining exact mutated input bytes and actual classifier results. This cannot qualify a real Native emitter. The two C7 and three C8 routes use declared narrow OS/trace boundaries. Returned descriptor tickets are allocated before open, a close fault follows an actual returned close, and a zero-write primary is acquired at the actual record exception frame before the later close. Assertions compare actual primary/later identities, origins, Source8 supplements and same-descriptor dispositions. Patch and trace restoration and unknown-descriptor holds remain visible in success and unwind paths. These are source observations only, without any actual direct9 outcome.

Required publication, assertion, representation, finalizer and terminal failures remain campaign failures. Expected failed target histories transfer before publication. Outputs retain qualified false and full20 false until actual terminal evidence, a different runtime review and genuine Root adoption. Explicit ticket and observer rosters do not establish a global or hidden-library resource census. No additional defect or smell was found in these examined mechanisms within the selected partial scope.

All 34 bootstrap IDs, 48 outer schedules and three expected-FAILED nested inner variants are retained. The nested failures do not earn inner Green credit. All 26 caller sensitivities remain unqualified. The original20 matrix is preserved, with only nine direct UNIT routes implemented and eleven production-main routes explicitly NOT_IMPLEMENTED. The ordinary child is preserved for its nonnative fixture role and is not called by direct9.

## Limits and remaining gates

This report approves no candidate source or runtime. D1 and S1 require a distinct normal successor and another independent full source pass. Caller4 must not be constructed from this nonzero report as though it were clean.

Actual new grammar, trusted entry/profile/file-only IO, independent actual IO assessment and adoption, execution-only syntax adoption, new finite grants, all bootstrap and caller sensitivities, direct9 runtime evidence, independent runtime review and Root result adoption remain pending. No new Root actor, grant, result or source operation was created by this review.

Original45, separate extra3, original20 and the eleven missing production controls remain due. Direct C7 does not qualify Q277 mode, fchmod, private 0600/0700 retention, actual 0755 discrimination or dual archive-close behavior. Source8's separate wrapper assessment, fresh genuine Base capture and assembly, application access/readiness contract, actual application/adoption and external full after catalog remain unresolved or unqualified as recorded by Root. No Source8 whole-controller approval is renewed here.

ParentMonitor, the 27 observer requirements and 28 variants, OS/ABI/sample/C2, full Native execution, provider completion and F387 product approval remain unqualified. F375's finite35 observations provide no Native17 or full26/29 credit. F386 LOCAL completion and integrated ancestry, actual Q194 characterization, NativeAll/PythonAll, Word 16.115, the unchanged 49 hash baselines, quiet-window resources, hosted CI, SemVer union and final sprint acceptance remain pending.

## Review method and handback

The review used plain source text, JSON, hashes and stat observations only. One reviewer-owned metadata inspector assumed all CLI descriptors used the same textual Python label and stopped on an H row. That row correctly contains the actual pinned Python path. The remaining rows were read separately. This metadata utility assertion is not a candidate failure or finding.

No product source, authority, shared record, custody evidence or packet file was modified. No Git, network, HOME, cleanup or candidate execution operation occurred. The only write is this assigned independent review. The explicit report prose check and SHA-256 are returned to Root separately. The review ends here and returns the sole canonical writer lease.
