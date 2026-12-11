# F-X367, microscope, pass 1

**Reviewer**: Codex /root/contract_360_fresh, actual independent nonauthor of the F367 formal implementation, tests and prototype.

**Reviewed**: Immutable micro-input2 working snapshot against claimed Base eb9c5b5401d301961609b6d164d90440bca767ea. Six existing files,881 added lines: lower document721, Native document152 and2lines in each of HLD03/04/10/12. Working patch SHA256 072a259bab7571791bbdcbbfd0892a4b0092129e94f077a5878fcd7539dd5d88. This review concerns that exact snapshot, not the author's changing live worker or later evidence.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

0 defects found.

## Smells

0 smells found.

## Nitpicks

0 nitpicks found.

## Correctness and contract

The production change is confined to the existing predicate's local traversal. It uses the existing WordOwner::key typed role/address pair. All eleven role tags remain distinct. Owners are actual borrowed nonzero-sized records. The caller's roots and their owned descendants keep them alive and immutably borrowed for this call. The key retains no owner, Arc, Source, operation or registry. Existing revision content_paragraph and control original_resource_runs accessors return stored borrows, not temporary reconstructed owners. There is no callback or compared interior mutation introduced by these accessors. See SOURCE358/crates/rdocx-oxml/src/document.rs:1583, :10201, revision.rs:700 and content_control.rs:2698 under the immutable input directory.

A successfully recorded first visit still performs its original local checks and schedules the original successors. Skipping a later alias is valid for this universal forbidden-owner predicate: an encountered false exits the entire call, and every queued descendant of a recorded owner remains scheduled. The set is not a recursive completed-result memo or proof of writer authority. It is dropped on ordinary return or unwind, and cannot survive later edits, COW or threads.

The complete original match body and successor edges compare byte-exact with FORMAL-EVIDENCE/BASE-original.rs. Field, paragraph bookmark, paragraph tab-stop and prior-paragraph tab checks are retained. Control stored-original runs, current content and revisions remain. Typed revision paragraphs, legacy runs and nested revisions remain. Ruby annotation runs and the existing anchor text/body paths remain. RawXml still returns true without parsing. Ordinary run tabs/comments remain permitted. No additional drawing or future F358 Ruby policy is silently selected. See frozen lower document.rs:10293 through :10448.

## Panic, allocation and structure checks

HashSet::try_reserve precedes insertion of an unseen key. Failure leaves that key unrecorded and executes the original match. Previously recorded keys remain usable. contains and insertion use only the concrete integer pair with the standard hasher. No new error, product cap or input quota is added. Existing pending-Vec allocation remains. HashSet/hasher initialization and metadata growth add ordinary work, and allocation failure may retain old expensive traversal. This is not a universal runtime or allocation-free guarantee. See frozen lower document.rs:10212 through :10280.

No production indexing, unwrap, arbitrary arithmetic, persistent state, new public API, trait, generic parameter, feature, module or file was introduced. The test-only usizeMAX override reaches actual reserve failure rather than pretending an error. Test counters and event vectors are cfg(test), and are not product quota or work accounting. No metadata borrow crosses recursive model comparison, because this predicate neither invokes that comparator nor adds recursive traversal. No new production panic was identified.

## OOXML and caller boundaries

No parser, writer, namespace, child-order, byte-preservation or supported-input rule changes. Existing Native callers retain their independent equality, Field-token, byte-partition, frame, namespace, resource and Source guards. Native production is unchanged by the152-line test insertion. Python qualified_block remains unchanged and still requires alignment, owner Field exclusion and both predicates. See frozen Native document.rs:11355, :11395, :11408, :11611, :11662, :12567, :12761, :12864, :13051, :13089, :31857, :32160 and frozen Python document.rs:5801. A true predicate supplies no Source, writer, delivery, callback or budget authority.

The four HLD additions describe the current local-set mechanism, separate qualification boundaries and distinct work observations. They do not claim F366 public completion or change a callable or allowance. Future owner graph changes, including F358 composition, require reconciliation against this pinned policy.

## Test and measurement audit

Inspected actual original and fixed fixtures/assertions, not only aggregate counts. Corrected actual original artifact bf775cea1e4ea50414b94f95d2fcdf731a7d3c4bb61ef496f0ecbba8e4c7e7c0 compiles0, passes original6 and fails the work assertion with47actual checks versus20distinct owners. The earlier assertion of pops versus unique owners is preserved as unsuitable fixed acceptance. The corrected CHECK observer is immediately before the original match. POP observation remains before lookup and is not relabeled as checked work.

Fixed lower artifact f6693f49de05d4f5c317bd80f889a278ba3fd5ca8b5f318e341b94e090c3f2f6 compiles0, passes owned11 and existing1. All38original Boolean rows match. The independent restricted inventory deliberately permits only its concrete paragraph/run/revision fixtures and rejects other kinds rather than serving as an alternate eligibility implementation. At depth12 the fixed graph has170pops,104checks and66skips. Successful-work assertions compare expanded keys with independent typed-key inventory, while successor counts observe actual pending growth. Early false successors are explicitly unmeasured. See frozen lower document.rs:33919, :33948, :34306, :34320 and :34357.

Actual tests distinguish simple/complex Field, late Field after shared owners, stored-original Field after current clear, legacy-only prior tabs after canonical clear, distinct equal-text cells, direct mutation at the same address, COW, fresh calls and another thread. Reserve-all true and false graphs preserve47/768original checks, and partial failure proves previously recorded keys still skip afterward. These directly challenge the preserved policy and fallback. See frozen lower document.rs:34144, :34222, :34249, :34419 and :34476.

The first Native artifact1f8085d0a2d3b02b01d786bc0d64b1d6b8d23e986c9738c90bbe4c5cbec6b6b7 compiles0. Its exact1815-byte constructor/direct third-block predicate and30/31/32/33neighbors pass, with actual typed roots1/1/1/0 and unchanged package bytes. This is direct-predicate qualification, not a complete rebuild. The other first-Native test fails because instrText in a comment did not satisfy the actual fldChar/fldSimple lexical guard. That known fixture-premise failure is preserved and not counted as product RED.

Input2 corrects only that owned Native test. Its actual positive lexical Field premise, both block sides, all four frame placements and distinct-byte premise were inspected. The initial positive reuse assertion prevents the frame/Field negatives from being vacuous. Corrected Native2 execution is UNPERFORMED at capture. Its source plausibility is not credited as a passing run. No stale failure remains asserted as a defect in the corrected snapshot. See frozen Native document.rs:102438 and FORMAL-EVIDENCE/NATIVE-FIRST-CLASSIFICATION.json.

## Exact authentication and limits

All436manifested files authenticate exactly under MANIFEST SHA256 024ab7e334122488a79759f2afbaa91e238577f075afd5ab0a519f428771a0ca. All358Source files match INPUTS358.json SHA256 6a16ef1ee65af41f33842de87b4b1cea047e73b0abe10a9941e805e88a188ea5. Approved plan SHA256 7c5e2aa06f95afcd45ba7821cbec7fdff2d4abf7884746b8276ddd72920ca9df. Lower SHA256 3863ab1f80ca34ac3a19b16a9f03ccac8cb0c6c3bfd6b80b2f95ea8e1e955235. Native SHA256 739513432e5b19326e1aaae1c58beadaf767e205255b9008a7085605a911b17c. Revision remains781a40f7 and Fielda90eaa01. Baseline49 is unchanged a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb. The historical audit's top-level JSON member count2 is explicitly corrected to49entries, not used as baseline evidence.

Read the snapshot AGENTS/CLAUDE/workflow, approved contract, previous independent contract reviews, relevant HLD intent and microscope/verification rules. Generated microscope/verify/implement/start/complete adapters match their canonical snapshot sources. Worker status and progress identify the claimed in-progress implementation and retain failed evidence. No current live-worktree or mutant state was substituted for this input.

No Cargo, executable replay, probe, source change, fix, formatting or evidence-packet write ran in this audit. Only this report was written. Later corrected Native semantics, remaining Source/current-context groups, ten fresh mutants, exact restoration/final positives, Native all-target check, strict all-target/all-feature Clippy, fmt and other outstanding scoped gates are NOT passed by inspection. Applicable snapshot evidence must be reconciled with final shipping hashes before adoption. A changed implementation requires affected review.

All final Source/Native/Python/binding/CLI/WASM/schema/Word/hash49/CI/three-host SemVer/F286/RSS/timing/fullverify/sprint-review/delivery debt remains. F366 complete public rebuild/report/save/reopen/target acceptance remains separate. This report supplies no Source permission, lower public gate, integrated LOCAL decision or feature completion.

Correctness, contract, panics/resources, OOXML, tests/provenance and structure produced no findings beyond the explicit unperformed gates. Defects0, smells0, nitpicks0. Audit ends with this report. All ownership returned to Root.
