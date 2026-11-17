# F-X375 tests-only Source assessment, pass 4

**Reviewed**: tests4 HANDOVER first, approved canonical plan/Q133 ruling, Source3 assessment, actual Base2 compiler diagnostics, complete forward/inverse three-call delta, affected integration helper contexts, pinned local API, full owned-block multiline API search and preservation catalogs.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

W denotes `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x375-codex`. P denotes `W/.claude/scratch/F-X375-tests4`. The reviewer authored neither Source3 nor Source4 test corrections. Only this canonical report was written. No Source, scratch, status, plan, evidence or other report changed. No script/import, AST execution, Cargo, formatter, test, runtime, target/process probe, policy or cleanup was performed.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Correction and API assessment

The independently read complete integration BEFORE/AFTER diff agrees with SOURCE3-TO-SOURCE4.patch. Exactly three calls gain `.resolver()`: element resolution at `W/crates/rdocx/tests/integration_test.rs:53495` and `:53536`, and attribute resolution at `:53570`. The forward/inverse patches preserve all other bytes. This is33 added bytes and no newlines. Current integration matches P/AFTER-tests-integration_test.rs and its BEFORE file matches Source3's afterimage. Current Native and Python files directly compare equal to Source3 and to their Source4 BEFORE/AFTER snapshots.

The actual pinned quick-xml0.41.0 source remains the API authority. `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0/src/reader/ns_reader.rs:121` returns `&NamespaceResolver` from `resolver(&self)`. Its `name.rs:870` and `:877` resolve element and attribute QNames with their distinct default-namespace policies. The lifetimes described at name.rs:848 and implemented at :858 tie namespace bytes to the resolver and local-name bytes to the QName. Independent hashes retain ns_reader.rs `7ab687c3e93b896554f5754bd7c76042664f01d23cbfacb99605725c7ecc4a35` and name.rs `f2ac828a48ca16d6d605949771d57a1eb00829a93a6556c682971cf5f28cb336`. No network API/version assumption is used.

At integration line53495 the resolved namespace/name are consumed in the same event arm before the next read or buffer clear. At53536 namespace bytes are copied into an owned Vec, while the local name is used only within the event arm. At53570 resolved attribute bytes are checked locally and the retained tag value is copied into an owned String. Multiple resolver calls borrow immutably. No namespace/local/attribute slice escapes across a mutable reader advance or clear. The original QName, bound Word namespace assertions, foreign marker discrimination and full payload/order checks remain exact. No new lifetime or semantic issue was found. This is static Source assessment, not compiler acceptance.

## Comprehensive call audit and preserved acceptance

An independent multiline-whitespace-aware search covered each complete owned Rust block, Native table lines3701 to4364 and integration lines53395 to53798. It found zero `reader.resolve_element` or `reader.resolve_attribute` calls, including split-line forms. It found exactly six `reader.resolver().resolve_*` calls: Native3744/3888/3894 and integration53495/53536/53570. These agree with COMPREHENSIVE-API-AUDIT.json. The audit is scoped to the entire new blocks, not only the three reported errors. It does not establish every other Rust type or fixture premise.

Canonical sole-plan SHA remains `d655b30917f18ae49a31da8e16503fcf875c6cd4dcbf1134dc66d997b3f6bc41`. Q133 is the same-owner implementation API correction recorded at `docs/sprints/CURRENT_SPRINT.md:1276`, BACKLOG.md:1329 and SPRINT_PLAN.md:4785. It does not amend public behavior or relax the plan. Root's explicit bounded Source4 grant extends this same cause to the integration calls exposed by the later check. Source3's clean bounded assessment `78b131b83f3479096c6aa9f256dc9c682c03f0c2f958cc2c14dbf1083a24c688` remains historical Source evidence, not proof that the dependent integration compilation had passed.

All assertion and fixture expressions remain unchanged. The six setter directions, literal boundary/raw-ordinal ties, equal-ordinal controls, raw bytes/sentinel, qualified serialization, saved/reopened rows, atomic refusals,15-artifact Native/Python bridge and separate fixed-only zero-cell fourth-argument control retain their approved obligations. There is no new public API, product repair, classifier/admission change, omission binding, F376/F379 scope change or weakened expectation. Intended assertion line numbers remain Native3862/4250 and integration53712 because no newline changed. Future controllers still require current Source/catalog hashes and refreshed byte offsets, rather than old guards or compiler-error locations treated as semantic witnesses.

WHOLE-ORIGINAL-INVERSE.json records exact whole-owned-insertion removal for original Native `b850604983eb827ca7134b8d3728402fc099cc3999733807cc772d8a0c4b8e4b`, integration `312e2f249adce22f3acb23db4138ab4652423a95240377685d2c156ecc2883ba` and Python `63b9bab7cd9d030a0eb9dda72a7dc314e907588d0f2bbd3c24802e6643b83fbf`. It records other5130 tracked files exact and Source1/2/3 packets preserved. These are attributed static preservation results, consistent with the independently compared complete three-call delta. Root separately authenticated Source4 with5258 checks/191568404 bytes/0 errors. This reviewer did not rerun author scripts or impersonate that full catalog authentication.

## Actual failure and remaining gates

Bounded inspection of the actual `W/.claude/scratch/F-X375-base-run2/inner/check.log`, SHA-256 `983e992f93eeb3e810c6dd0b6562ea4e076c3a8e052b626afab54829b7d1bb55`, confirms exactly the three E0599 integration receiver diagnostics at the corrected lines. Root's sealed Base2 manifest retains session50217 outer exit1/check101,268 members,467 archives/234 current witnesses, two clean waits and no selected tests or semantic RED. It is not replaced or converted into a successful check by this correction.

Independent hashes match Source4 HANDOVER `0152aae646c617ce8471e5559830f535dd05ac65b3c971778854f3af6347b93b`, manifest `f56efc2d38a5d08eb4cbedaaa18d1b06a05b562fdd9d7a2cc5248a8d989b2785`, integration `0e721bcb788e59e8e10680476621fac500aacc5b00e223d0a0ce02c50ee024cc`, Native `77e97a92ab8f3a54ddf1abcf095e5ba7deb4bca59ed5f6e039c6d1db5e718e3b` and Python `8e71eb2809f83638394f2c610f975f925fd4b08c7b1e6cbe1b5f9c58adb26fa1`.

Actual type/check/build, positive selector membership, fixture/control admission and valid-premise Base RED remain unproven. A new exact guarded controller and distinct execution grant are required. Product repair still waits genuine semantic RED and its own grant. Fixed six-direction GREEN, installed Python provenance/results, compiled mutants, scoped/HLD/product microscope/integration and all original schema/Word/typing/Source/resource/hash49/CI/SemVer/F286/full verification/final gates remain due. Review ends and ownership returns to INT.
