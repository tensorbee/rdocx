# F-X362 inert reader-scope implementation, pass 1

## Verdict and independence

0 defects, 0 smells, 0 nitpicks in the bounded inert implementation.

I am the actual independent reviewer contract_362_fresh. I reviewed the preceding F362 design and N1 caller-inventory amendment, but authored none of this Source or its tests. Those design reviews retain their provenance and are not substituted for this implementation assessment. This is a private preapproval implementation review, not the formal in-progress microscope, full F362 approval or a sufficient inventory certificate.

Reviewed scope is one existing lower document.rs file, eight exact edits comprising seven production edits and one existing-module aggregate. Independent line comparison finds188 additions and1 removal:11 production additions/1 removal and177 test additions. No other compiler or tracked source changes belong to this phase.

## Frozen inputs and procedure

Canonical sprint/s96.1 is2b77bbfa60aa04b600fcc06a9eb29f5170dae702. INPUTS is /private/tmp/s961-unit-scope-implementation-review-input1/INPUTS.json, SHA256 c4a5c1e55e402a9e25521f0872a65dcb1d2f67554c4ed97ce5f8042c72b1de3b. I independently streaming-hashed every151966 pin before review and again immediately before writing this report. Each pass matched all73629791363 bytes. The two mutual report exceptions are outside those pins. Private353 work was excluded and not accessed. I did not assess the parallel F357 implementation.

Read the actual Source and runtime HANDOVERs first, the applicable repository/workflow and canonical microscope aspects, sole F362 plan and progress, cited Source/Field contract and actual affected source. Prior source-backed design conclusions are reused only where their underlying source remains exact. No Cargo, test, executable, formatter, Git, status or remediation command was run. Pinned target and archived artifact bytes were read for authentication. No target output was modified. I wrote only this report.

Source1 contains379members, manifest aac537be43484f1dff4a5a6927800de648df166b18946bca1c120f820e0a0ccc. Runtime1 contains473members, manifest6851659eac75214ebb6c0063a459493e78b855929e19d8f044cbb2f3e9b261b0. I independently authenticated every member's hash and recorded size, normalized their actual manifest schema and compared current compiler/tracked catalogs. Only crates/rdocx-oxml/src/document.rs differs among358 compiler and5062 tracked paths. All357/5061 other inputs remain exact.

The source snapshots, unique eight-edit inverse and current tree agree. Reversing every exact after-hunk independently restores the ENTIRE prior file a0b8a5a05c6db738876520a75eb6a749af2cc9a137474e60af74846386aac462, including all old tests. Current lower document is107f384ae0c73caa142d8af71fd99d4e9adc9ca5c233776f9ed7f3cf7ebf4438. Nativefff376, template898f, text3a69 and Field3057 source remain unchanged. The prewrite metadata-schema attempt is preserved as a setup failure, not compiler or semantic RED.

## Implementation correctness and authority

Source citations below refer to /private/tmp/s961-f362-effects-current1/tree.

At crates/rdocx-oxml/src/document.rs:3096 the new private Option<bool> belongs only to ConstructorFailures. The sole literal initializer at:4139 sets None. The separate direct qualifier at:5238 therefore cannot certify a complete event observation. No public getter, ReturnedWordRead duplicate or production permission consumer was added.

The existing complete planner at:8941 retains its earlier qualifier and all fallible work. Its local Boolean at:8970 observes the SAME original Event::Start at:8976 before classification. No reader advance, subtree helper, prefix lookup, payload clone or new pass is introduced. Raw/discarded classification does not skip the main Reader's events. The sole Some assignment at:9263 occurs after the existing EOF branch and before successful return. Earlier failures produce no returned constructors. Existing admission after planning remains mandatory. EOF here is successful planner completion, not independent schema or whole-model validation.

The predicate agrees with the actual raw consumer at crates/rdocx-oxml/src/placeholder.rs:4322, which selects Start-local txbxContent before exclusions and namespace decisions. Empty is distinct. The core local-name helper at crates/oxml-core/src/xml.rs:447 uses the first colon, matching the actual pinned quick-xml QName behavior checked in the prior design assessment. Comments, PI, CDATA and escaped markup remain ordinary non-Start events. The observation can conservatively include descendants later skipped by the consumer.

All four direct planner calls remain actual consumers: prepare_part at document.rs:8637, plan_original_capture_records at:8930, admit_reader_source at:9324 and admit_actual_field_reader at:9420. Each observation describes that exact input, including a fragment. None independently establishes whole-document installation.

with_original_offset at:3119 preserves the field while remapping original diagnostics. Nonzero after_insertion at:3141 clears it before the existing transforms, while zero preserves it. Existing checked arithmetic and unrelated selector invalidation remain unchanged. prepare_part at:8752 applies that invalidation to actual namespace insertion. document_block at:8795 clears it when adding a synthetic wrapper. Exact-byte reuse and fresh-admission transformation paths retain their prior policies, as reviewed in the design pass and protected by the whole-file inverse.

A full search finds only the declaration, initialization, local observation, success assignment, insertion invalidation and tests. There is no production read of this bit for hit selection, Field preparation, work, allowance, role, ordinary publication or reader bypass. Existing read-facts installation and weak current checks remain unchanged. Constructor observation can precede a read and persist after family replacement. It does not certify a current immutable model, Field effects, package, namespace frame or Source permission.

## Actual tests and recorded execution

The aggregate starts at document.rs:15047. Its admission table independently declares literal presence expectations. Each row collects a real admission result before asserting its bit, with no refusal-to-false conversion. A21 splits both a token name and a UTF8 sequence through actual pieces input. All21 admissions reached their assertions: A03-A13 andA21 have Start presence, while ordinary/PAGE, Empty, comment, PI, CDATA, escaped text, BOM and declaration controls have absence. Opaque/MC/VML/DML tokenization success is not typed-schema or rendering acceptance.

R01 proves completed constructors before read-facts installation. R02 inspects the actual returned PAGE Field and cache7. R03 keeps actual Source and token clones. R04-R06 exercise second joint, legacy and notes-family replacement independently of constructor persistence. R07 obtains the actual failed paragraph reader result and verifies the prior installation survives. R08 asserts the foreign Source error before any equal-bit inference. The retained raw first errors are the qualified Word p root error and the foreign-operation error respectively. P01/P02 exercise real PAGE header coordinate mapping for absent and present observations. P03/P04 check zero/nonzero insertion and actual header-coordinate shifts, not just the Boolean.

I matched all33 raw JSON rows to ACTUAL33-ROWS, including reached stages, null errors and independent expected values. All33 passed. Each selected listing contains its exact single function. The two unchanged old functions also passed: reader model/side-effect equivalence and joint-source observation purity. The latter's old serializer was NOT expanded for the new primitive, so its old snapshot cannot establish equality of every new state field. The new aggregate separately observes that field. Its retained202 snapshot is not a hard202/factory0 inventory result.

I checked the actual8 inner child receipts and waits: check, one no-run build, three listings and three exact functions, each waited0 with qualified PID/PGID/UID/start and source/output binding. Outer controller81586 has its own actual waited0 and qualified direct launch. Requested direct Popen cwd is distinguished from unavailable fast-exit cwd observations. There was no recorded timeout or observer gap. Final recorded ownership checks concern the owned processes and exclusive target only.

The actual fresh:false lower executable is67c2ce9d9a2228d4739ffba232f1a13bb58f40b31adc881bfbc118e678da2c88,21537752bytes. Current and archived bytes match. Semantic profile is opt1/debuginfo2 with assertions, overflow checks and tests enabled, features empty. All57 reported dependency outputs match current size/hash/mode. This lower build makes the earlier Native target dependency proof HISTORICAL. Its archive remains past evidence and is not relabeled current Native execution.

## Costs, unavailable criteria and handback

The implementation adds one optional primitive to an existing allocation, one local Boolean and a borrowed local-name predicate per already read event. It introduces no new heap allocation, parse or retained graph. Actual ConstructorFailures size208/align8 and Option<bool> size1 are observed only on this host/artifact. Old size and delta remain unmeasured. No padding, allocator, timing, RSS or zero-memory inference follows.

No A1-A12 or B1-B4 full-story criterion is completed by this bounded metadata work. Sufficient normalization-introduction and Field readiness/effect proof, current Native model/frame/package/error correspondence, notes/publication join, actual first ingress, hard physical202/SAMEreaderArc/factory0, API, mutants, strict, formal LOCAL and all final riders remain pending. No Native H/PAGE/factory0 campaign ran. Paid consumers, Source/work accounting and sticky/first-error policy remain mandatory. The new bit is inert and insufficient for reuse.

All review ownership is returned to INT. Root retains the unified freeze until both actual reports are fully read and the shared pins independently reauthenticated. This pass ends with this sole report, without remediation, Source continuation or a confirmation pass.
