# F-X354 residual application helper source, pass 1

## Verdict and independent scope

Defects: 1. Smells: 0. Nitpicks: 0.

The current helper checks Root's supplied grant digest against one read, then parses authority from a different read. That does not bind the consumed authority bytes to the checked digest. D1 blocks a clean source disposition. The remaining inspected preservation, physical qualification, exact source selection and one-write flow match the stated finite mechanism. No helper, application or runtime outcome is established here.

I authored none of this helper, its source proposals, ancestors, metadata or Root records. My preceding Native22 grammar review is a separate ended task and supplies no acceptance here. I read both preparation/author handovers first, F354 draft contract and current progress/status, current P4 source0 reportd4b36bc7, full current helper, contract, unissued request, complete ancestor/checkpoint directions, original reviewed mechanism report8dc5b115 and all documentary operands. Only this assigned report was written. Inspection used text/JSON, independent whole-file and directory enumeration, physical metadata, hashing and complete diff comparisons. No candidate parser, AST, compile/import, candidate function, helper/application execution, Source/Target root or member observation, actor/grant/adoption, Cargo/body, process probe, cleanup, shared/status or Git mutation occurred. External Root binary copies and frozen catalogs were inspected without opening original Target members. Held trees and old B14 were untouched.

P denotes `/private/tmp/s961-f354-residual-application-preparation2`. A denotes `/private/tmp/s961-f354-residual-application-author2`. H denotes P/APPLY-RESIDUAL-METADATA1.py.txt. S4 denotes `/private/tmp/s961-f354-residual-contract-source-proposal4`. D denotes `/private/tmp/s961-f354-restart68-root-decisions1`.

## Defect

### D1, the parsed grant authority is not the byte buffer whose digest Root supplied

Primary citations:

- P/APPLY-RESIDUAL-METADATA1.py.txt:108
- P/APPLY-RESIDUAL-METADATA1.py.txt:109
- P/APPLY-RESIDUAL-METADATA1.py.txt:112
- P/APPLY-RESIDUAL-METADATA1.py.txt:241

H:108 checks h(G.read_bytes()) against the exact Root argv digest. H:109 opens/reads G again and parses that second result into g. All issuer, purpose and authorization assertions then consume g, including the true permission fields at H:112. The second byte buffer is not hashed or compared with the first. H:241 later hashes another current-path read, rather than the retained parsed authority buffer.

A concrete source-level counterexample is an original Root grant A, a different JSON grant B returned by the authority read at H:109, and A restored before later rechecks. A can retain the same exact subject/reference fields while denying the application flag that B enables. The first and later digest checks pass for A while the permission assertion and subsequent mechanism consume B. Other hardcoded source/subject checks do not establish that B was the actual digest-authorized authority. There is no current precondition or binding operation proving those two reads have identical bytes. Private AUTH ownership and a prior path stat do not make separate read buffers identical.

This is not a claim that a grant changed, that an attack or physical interleaving was run, or that an earlier actual successful application consumed changed authority. It is the missing direct binding under the current exact digest-bound grant contract. The pattern is inherited from the reviewed fcd3 mechanism. That history remains intact and does not waive this newly identified source defect.

Read the grant once into a retained raw buffer, hash that exact buffer against Root's argv digest, then json.loads the same buffer. Preserve path/mode/owner/link checks, later current-path rechecks, all permission assertions and the exact source/write boundaries. This is a narrow authority-input correction, not a request to claim universal race or lifetime immunity. Preserve the full nonzero helper/report and directions before authoring a separate successor and obtaining a changed independent assessment. Root owns Q registration. No repair belongs inside this audit.

## Exact packet and preservation authentication

P/HANDOVER matches6c4361daf86bf972cf896819cbcccc604e736ff5b50c203f4379e6309853c8c7. P/MANIFEST matchesbf3829c1e79dd66b685c0299dc57414edf7f8167bb545c5a5578e98dc4e39a4b. Complete independently enumerated membership and full physical rows match19 payloads,240592 bytes and no descendant directories. A/HANDOVER matchesc7cfa7746244d85332e760c190768969c8387e59c6a0ff58176286e730d3b68c. A/MANIFEST matches6913cfb4f0c7f3571c3db0d5a11daffb503a6e02d838c97c16b4404d00f754ce, with285 payloads,120858444 bytes and25 descendant directories. Historical copied manifests remain documentary records, not fresh Root runtime authority.

WHOLE-PRESERVATION1 independently matches all four current original/copy memberships and full file/directory rows. Original preparation1 has18 files/one root-inclusive directory, original author1 has242/21, current source4 has8/one and source4 author history has12/two. Their complete copies preserve exact bytes, full modes and mtimes with distinct single-link file identities. Original unsealed refusal-bearing P2/P3 checkpoints remain unchanged. The actual current source4 report copy equals canonical d4b36bc7 exactly, preserving its0D/0S/0N source-only scope.

The full26896-byte helper matches01d510cbf970916f77cd1c888bbc3fd92e6ba1548adc2109a6cc8d9cadcb9df1. Its27989-byte complete reviewed ancestor remains fcd3dee043a13c907b2aac87e2f9e770cd3f283df274fa2dfb35bf4f3064fae2. Both39986-byte full ancestor/current directions independently regenerate exactly, two hunks each. Both8285-byte whole unselected-checkpoint/current directions also regenerate exactly, seven hunks each. They explicitly remove the old unconditional draft refusal and reconcile current source4/auth2/report bindings. The old checkpoint is not relabeled operative or independently clean.

All nonnull short references across current inputs, request and correspondence independently match their actual files. The input dictionary and request future_expected_fields agree completely. Thirty-six unique referenced paths include the extra complete-helper-before and direction records. The explicitly pending own-review path has a null row and remains future authority, rather than a failed current input. My initial metadata traversal tried to read that absent own-review path before distinguishing the null row, then stopped. Corrected complete metadata checks passed without altering any evidence. That was an auditor schema assumption, not a candidate failure or additional finding.

## Selected source and physical boundary

S4 manifest2aaa905c and source reportd4b36bc7 are actual nonnull current operands. The whole Native beforeimage is4676046 bytes,4e804f2d86b1ea8e2865abe0b07ef4841c02a4e62c2b871bf542f86f1759de87. The afterimage is4685757 bytes,843a76125d3c92239fabab1f583d5357b25ac772740534d2767b6d7d5b3f4e5a. Both complete10573-byte source directions independently regenerate exactly with two test-only hunks. These source image files are documentary proposals, not a current Source observation or application.

The separately frozen full S4 file table includes every short-manifest payload plus its manifest. Every actual current file full row/hash and every descendant-directory row match. H:191 requalifies exact full membership and rows before and after, requiring a separately fresh full nine-field Root root observation. The own preparation likewise requires exact member/directory rows plus a fresh Root root row. Neither short manifests nor historical author root rows substitute for that separate future observation.

The frozen before catalog8c52eb7c has5338 files and its Native row matches the actual source-proposal beforeimage. The frozen directory catalog has146 root-inclusive directories. These were read only as documentary data. H:205 requires a future complete actual Source scan to equal every frozen row, and H:213 restricts the full forward/inverse transformation to the exact two-hunk P4 image. No live Source file/root was inspected in this audit.

The sole allowed mutable Source file is crates/rdocx/src/document.rs. Target access is restricted by source inspection to its root/ancestor identity observations, with no member traversal or artifact-original read. Original artifact paths inside Cargo metadata are treated as documentary strings in both this audit and the proposed copy route. The future Source/Target must still receive Root's fresh actual qualification before execution.

## Current artifacts and preservation before the write

Actual external D copies independently match the current Cargo metadata and per-label custody schema. Native12bf48069a72f27c5669c6d000f47719cb0deb8919f947f1cb0745b935c7997d is203708216 bytes. Regression4c85ebf27bfe5973c29bd73e8176469e330db4167e34921a33827849f76c4c23 is236011024 bytes. Their exact combined439719240 bytes, full modes, mtimes and actual copy device/inode rows match current custody2cac5d3a. Copies are distinct from the documentary original artifact identities. Current Cargo rows state fresh false, test profile, intended Native lib and regression_test targets, optimization0 and debuginfo2.

The per-label source/copy/actual_cp_returncode0 schema is the actual current schema. No old rows-map or fabricated original argv/stdout/stderr is consumed. Future new cp children wait for actual success and record their own command/return/output facts. H:227 preserves both already external binary copies into new AUTH and checks their bytes/mode/mtime/distinct identities before any Native write. H:232 saves full before catalogs, then H:235 clones and validates the Native beforeimage. All preservation and complete pre-write reference/packet/source/Target-root checks precede H:247's single guarded Native write.

Afterward, exact file membership, all5337 peer rows and146 directory rows must remain unchanged. Native must retain device/inode/full mode/owners and match exact P4 bytes, size and full inverse recovery. Rechecks include both preserved binary layers and Target root. Full after catalogs and the finite receipt follow. No automatic rollback, retry, extra repair, Cargo/body run, new Root epoch or acceptance is selected. A partial failure remains a failure with its actual first error and partial evidence.

Historical combined source adoption/receipt, seven-body result, independent actual reviewc3e and finite Root adoption9c1bfa3d match their current referenced files. Their actual flat versus row-wrapped schemas are joined correctly. They establish finite current-epoch provenance only and grant no new application or semantic authority.

## Unchanged writer and authority limits

The2360-byte writer fragment remains exact8a0c8e35. The2098-byte guarded unknown-write boundary remains exact50cf48b8 and equals the reviewed complete ancestor's boundary. Raw first and later errors/origins, same-object occurrence separation, strict UNKNOWN-close live holding and no ambiguous close retry are retained. Actual writer-fragment source/control/adoption references retain their finite12-outcome scope. They are not promoted to wrapper5, whole-helper, read-copy/stdlib/global/process or lifetime qualification.

The future request keeps actual issuer/grant/request/application and own helper review null. Its prospective consumed own-review path is this assigned report. Future own manifest/root and source-root observations remain null. H requires a genuine new Root INT grant, exact helper/interpreter/review references, nonempty writer, exact residual purpose, Source exclusivity, no build/body, artifact preservation and separate source/helper source0 assertions. Denied candidate/Cargo, Target-member/other-source changes, new authority, HOME/repository/shared/review/Git/cleanup and residual/formal acceptance flags remain false. The managed isolated/no-site/no-bytecode/no-optimize profile and AUTH cwd are checked. D1 concerns whether the actual parsed authority bytes are bound to Root's supplied digest, not these declared permission values.

Smells: 0. Nitpicks: 0. No additional source-selection, preservation-order, documentary schema, packet/peer boundary or unintended-execution defect was found in this finite inspection. Missing runtime and disclosed broader resource debts are not manufactured into new findings.

D1 requires a separately preserved repair and changed review before current helper execution. Actual new Root grant, one-write application/receipt and independent actual assessment remain missing. Fresh source adoption, affected compilation, nonempty discovery and meaningful residual bodies remain separate later boundaries. Current P4 source0 and all earlier finite public/Source3/mutation/combined evidence retain their own exact scope.

Whole R1-R4/A1-A9 closure, formal design/claim/implementation/microscope/integration, provider/product completion, wrapper5/adverse waits and all global/lifetime riders remain pending. Hash49, installed bindings, Word/schema/Source, quiet resources, hostedCI/three-hostSemVer/full verification/sprint review/close remain unqualified. END with1defect,0smells,0nitpicks. Return the sole report writer lease to Root. No remediation or execution belongs to this audit.
