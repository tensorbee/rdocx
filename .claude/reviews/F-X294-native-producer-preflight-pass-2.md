# F-X294 Native producer preflight, pass2

Independent reviewer: scope_successor_design_review, Codex. Controller/remediation author: Root Codex.

**Affected verdict:0 defects,0 smells,0 nits. D1/D2 closed in source.** This ends the affected review. It is not an executed format check, compiler result, Native primitive pass or execution lease.

## Frozen scope and authentication

Read the complete131-line successor controller, exact D1_D2_ONLY.patch, revised inputs, remediation report and retained pass1. Compared the actual predecessor script/input and preserved copies. The supplied patch equals the complete actual P1-to-P2 script diff.

| Successor input | SHA256 |
|---|---|
| run_native.py | 7af68c4c636976ee4343e1e5e4866f7ba45ad68feb83bc7c141a309a5eaa6071 |
| INPUTS.json | c751d14b014a20cd1e8bde3d6030c49f42303dd273a5a19bdf8f0fff35610ae7 |
| MANIFEST.json | eba750ea4c232d80fc1adfa109ecd99bc34eed25864f37562eca0475f7ffbe73 |
| Retained independent review1 | fd21daace714a5d1f1cd3ca8859cb9d1529ce6a3e64e06065e36983f9ec76739 |

Authenticated all8 successor members by length/hash, all4557 original packet members and all4505 copied source files, every declared tool/config pin and both prior source-preflight/synthetic-result receipts. No mismatch. Packet/source maps are exact predecessor bytes. The only input-object changes are two formatter tool pins and effective paths, the declared formatter override prefix, and the new output path. Target, profile, jobs2, stack8MiB, exact test, source snapshot and prior actual11 synthetic results are unchanged.

The new output and selected fresh target are absent. Effective cargo-fmt/rustfmt paths match the declared1.97.1 paths. Actual formatter hashes are:

- cargo-fmt:34b8df30a0e7d654a9e9035a9e2461812559f3ed752674b8cfa4df5f634e7e9c
- rustfmt:ab19d01d0a7a3a901c62b6b013a98452d38084b5d7f446ccb20c5e83c10db99f

These are read-only custody checks. No controller, formatter, compiler, Native binary, product import, synthetic control or measurement was executed. Only this private review report was written.

## D1, successful producer digest binding

Closed at `/private/tmp/rdocx-s961-f294-count-native-producer-preparation-2/run_native.py:112-116`.

The actual emitted binary digest is captured once as produced_digest before retention. Both copies must match that value immediately after copying. ACTUAL_ARTIFACT records that exact digest. The retained artifact_binding then includes the original/retained paths, expected binary digest and actual receipt hash.

The common guards at the same file:57-58 compare both executable copies to the expected digest and guard ACTUAL_ARTIFACT itself. They run before and after listing and the primitive through run at:65/:83. Explicit final guards at:123-125 run before outer success. Thus coherent changes to both current copies cannot pass merely by remaining equal to one another. Missing/mismatched artifact or receipt stays failed. The phase retains no old-binary fallthrough.

The artifact guard is inactive only before a successful actual artifact has been selected and bound. That is appropriate for format/build preparation, where no test executable exists yet. It does not admit an executable from a previous run.

## D2, formatter tool and override admission

Closed at the same file:51/:55-56/:92.

The revised tool map pins actual cargo-fmt and rustfmt bytes. Their effective resolution is checked alongside cargo/rustc in every common pre/post/final guard. All nonempty RUSTFMT-prefixed inherited overrides are rejected before any child. The format phase remains the same read-only `cargo fmt --all --check`. No source/profile/formatter-policy change is introduced by this admission correction.

## Other affected categories

| Category | Result |
|---|---|
| Actual child custody | 0 findings. Popen PID and actual wait exit/raw paths remain atomically journaled at:75-80 before stream hashes or postguards. A later guard failure preserves the actual completed prefix. |
| Failure/selection | 0 findings. A failed source/tool/config/artifact guard or nonzero child stops dependents. Fresh target, actual Cargo JSON selection, retained executable and exact list membership remain required. No stale artifact fallback. |
| Source/counter semantics | 0 new findings. All4557/4505 bytes and the selected primitive are unchanged. Prior instrumentation/source review remains separate from this admission review. Native cfg(test) control is not a public count bridge. |
| Structure/resources | 0 findings. The correction adds one concrete artifact binding and two actual formatter identities in the existing controller. No product file/module/API/cache, policy allowance or timing consumer is added. |
| Test/evidence applicability | 0 findings. No old synthetic or Native result is relabeled as a successor run. The earlier11 synthetic controls remain prior applicable mechanism evidence. No confirmation campaign is requested solely for this source correction. |

## Handback

Return to Root for a separate bounded execution lease over these frozen hashes. All actual formatter/build/list/one-primitive outcomes remain pending. The review does not execute the proposed controller or establish its successful producer/runtime result.

Private release wheel/install/route/adoption and whole public count semantics remain separate. Original48 prerepair and later24 M/final-repaired elapsed calls, full ordinary/public/error/Source/held/schema/typing/package/native/hash obligations and F294 completion remain due under the unchanged plan. No performance, memory or causal repair approval follows. This pass ends here.
