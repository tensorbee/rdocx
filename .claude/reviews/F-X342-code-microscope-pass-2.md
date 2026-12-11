# F-X342, code microscope, pass 2

**Reviewer**: Codex `/root/contract_360_fresh`, same independent nonauthor reviewer as pass1, invoked by the INT under `/run-sprint`.
**Reviewed**: Frozen working diff on `work/f-x342-codex`, Base/HEAD `a76009fc92116a84a3e9ad875007984f50716237`. Seven files,3282 insertions and67 deletions. The immutable pass1 report and the canonical/worker Q96/Q97 amendment were read before the remediation and evidence.
**Verdict**: 0 defects, 0 smells, 0 nitpicks. Pass1 D1 and D2 are closed for this implementation and its scoped evidence. This is the implementation microscope result, not final sprint acceptance or feature completion.

## Defects

Zero remaining or new defects found.

## Smells

Zero smells found.

## Nitpicks

Zero nitpicks found.

## Findings closure

### D1 and Q96, actual write role survives retained-property replay

`crates/rdocx-oxml/src/paragraph_properties.rs:1463` now passes the actual `XmlWriteRole` through `write_ppr_with_positioned_raw`. Its three replay boundaries pass that role to `write_ppr_raw_before`, whose parameter is at `:2350`. All four retained-child helper calls receive it at `:2369`, `:2384`, `:2392` and `:2400`. This covers the merged border carrier, selected tabs carrier, unselected tabs and other raw children. Existing merge, position/order selection, transport accounting and writer-error propagation remain in place.

`crates/rdocx-oxml/src/text.rs:30788` now returns the original borrowed bytes for Source independently of whether an emitted frame exists. The existing no-frame and foreign-Word guards remain additional Publication restrictions. A Source paragraph can still create its own emitted frame, but that frame no longer authorizes the deletion. The intended Publication operation still removes only the selected canonical Word declaration from a `w:` root, with unrelated lexical bytes and descendant declarations preserved.

The new actual-caller test at `crates/rdocx-oxml/src/text.rs:51405` reaches frozen-input `ScopedWordOperation::source_model_paragraph` and nested `CT_Tbl` Source writing. Opaque, tabs and border children each assert complete retained bytes through both callers. Two foreign Source outputs retain their required declarations. Four Publication controls retain their respective omission or foreign-binding behavior. The two duplicate-known-property profiles are explicit checked-parser admission refusals, not alleged Source-operation failures or semantic RED. The role fix covers the replay paths themselves without changing checked versus unchecked admission policy.

Independent replay of the reviewed BAD3 artifact produces the exact six Source assertion failures. The restored four-test lower group passes. R1 removes only the role guard from real shipping code, builds successfully in its recorded producer stage and independently replays as3 passing tests and1 failure, with the same six Source discriminators. The original direct property test remains useful for its no-frame boundary, but is no longer presented as complete caller coverage.

### D2 and Q97, decoded binding identity is separate from retained spelling

`crates/rdocx-oxml/src/text.rs:11204` retains the original lexical value, while `:11208` obtains its decoded namespace identity. A source-local record updates both values together at `:11215`. The actual held-parent comparison uses the decoded identity at `:11303`. Required declarations still use the original raw value on the existing emission path. This is exact namespace identity, not case folding, percent decoding or general URI normalization.

The existing namespace-record validation already decodes these same attribute values with the same pinned decoder. The new identity value does not admit a new namespace syntax, bypass an existing validation error or introduce a distinct refusal policy. Source run behavior remains outside the held-parent omission and retains lexical closures.

The lower test at `crates/rdocx-oxml/src/text.rs:51508` exercises nine literal/decimal/hex spelling combinations and six required-binding contexts. Its independent output walker observes the actual nearest emitted parent binding and expanded opaque payload namespace. The actual rebound case uses an SDT owner that emits `urn:other`, instead of assuming a requested paragraph declaration survives its supplier. Absent, different, case-distinct, percent-distinct and other-prefix controls retain the exact required declaration spelling. Three Source URI closures remain literal.

The new Native test at `crates/rdocx/tests/regression_test.rs:420266` observes all15 contexts through ordinary and story publication,30 rows total. It checks actual saved parent scope, retained payload, required lexical values and successful reopen. BAD3 replay fails exactly six ordinary equivalents with nonliteral local spelling. All story equivalents and required-scope controls were already correct and remain attributed accordingly. Restored Native replay passes all30 rows. The earlier paragraph-owned requested-rebind setup is retained as a failed fixture assumption, not evidence that this remediation repaired F355.

R2 restores only the raw-value comparison in shipping code. Its lower four-test group independently replays as3PASS1FAIL with six equivalent-URI failures. Its separately rebuilt Native artifact independently replays with precisely the same six ordinary failures and all30 rows reached. This discriminates decoded identity from lexical comparison without weakening preservation of necessary declarations.

## Source and evidence authentication

The full remediation handover hashes to `51b8fc4b2873821e84fc1e4361218c9cce9742e2cb1fe3f371feadb9859cd9c6`. REVIEW-SOURCE.json hashes to `81d6e12426e677175c04c4202c10947f391b4aa1b48170f3c92c67a5118ef184`. The actual working diff matches `d68b4bce0f760b2bdbb73618ec25ca57b9f6fcd651d3c498eefa0f59ae839bfd`.

I independently hashed all5001 tracked inputs and all358 compile inputs against the worker. Their manifests match `2ca5f42c6ff7b7ea0732c9046371a6451d7fb3f53e9a22e3535f06d0b0c8b5ba` and `39080033eaccc545555f8635b7f7f82d7269f7a91cb3c07752f3d00aedfaeff2`. Every one of2866 new evidence files authenticates under manifest `62648efd82e18d77e5593d0d1e0d443c731ef96350bf791c99a0b4b17562fb94`. All12127 original evidence files also reauthenticate against their unchanged initial manifest. The15 new build/test receipts and17 retained executed artifacts remain individually identified in that evidence.

The new BAD producer is the exact reviewed bad production text/pPr plus the new assertions, not the original claim Base that predates these introduced defects. Comparing the retained reviewed text with the BAD source preserves the complete production prefix and existing tests, with only the new test insertion at the test-module end. The pPr BAD source remains64f21c68. Both BAD3 builds actually succeeded before their assertion101 results.

The Native BAD2/BAD3 source archive is explicitly reconstructed from a retained source and exact fixture-refinement script, then hash-matched to both original compile manifests. It is not described as a contemporaneous capture. The lower BAD source images directly authenticate. Early failed fixture assumptions and checked duplicate-property refusals remain preserved separately from the final reached assertions.

The entire original regression source remains a byte-exact prefix of the current file. Thus original120 inputs,40 raw literals, all120 expectation blocks including the four proved provider updates,32 order rules and five lexical/sixteen border cases were not repinned by remediation. Native document.rs remains `efab41f42381d92796899207808aed689b67cb58792c1afc4d532d7af5b2b8ac`, containing only the original18 F320 expectation rows/comment relative to the actual claim Base. No earlier whole provider file was substituted.

I independently compared all1205 newly saved original-corpus parts with initial RESTORED parts. Every byte matches. The original1137-equal/68-declaration-only proof therefore retains its exact output applicability. This does not generalize the finite corpus to arbitrary Source or final-provider qualification.

## Independent immutable executions

Selected test bodies and helpers were inspected before replay. The only selected optional dump path, `RDOCX_FX342_DUMP`, was unset. Outputs were captured in memory with pinned Rust1.97.1 PATH, stack8388608, one test thread and PYTHONDONTWRITEBYTECODE=1. No Cargo, probe, source, target or artifact write occurred.

| Identified artifact and selection | Actual reviewer result |
| --- | --- |
| `bad-direct3/executed-unit fx342_m1_` | Exit101, both new tests fail. All8 Source outputs and15 emitted URI contexts are reached. The six Word Source and six URI-equivalence failures are exact. |
| `bad-public3/regression_test fx342_m1_` | Exit101, all30 rows reached, exactly six ordinary-equivalent failures. |
| `restored-direct/executed-unit fx342_` | Exit0, all four lower tests pass. |
| `restored-original/regression_test fx342_` | Exit0, all three tests pass, covering lexical5, border16 and NativeURI30. |
| Restored original corpus120 | Exit0,120 legs reached. Retained complete output includes1205 parts and32 equal order verdicts. |
| `restored-original/rdocx fx320_` | Exit0, all three F320 tests pass with their original approved pins. |
| R1 Source-role shipping mutant, full lower group | Exit101,3PASS1FAIL, actual Source-role test fails. |
| R2 raw-URI shipping mutant, full lower group | Exit101,3PASS1FAIL, actual decoded-identity test fails. |
| R2 separately built Native URI test | Exit101, all30 rows reached, exactly the six ordinary-equivalent failures. |
| Refreshed K4 frame-only shipping mutant, full lower group | Exit101,3PASS1FAIL in the original lexical/frame test. All Source/URI tests pass. |

K4 now preserves the independent Source-role guard and removes only the frame/foreign checks. Its new3PASS1FAIL result supersedes the old guard-domain interpretation without relabelling the historical0PASS2FAIL execution. K1/K2/K3/B1 remain historical literal-URI/Publication-domain controls with explicit applicability, not current full358 executions. Their original sources and semantic counts remain immutable. The new Source and character-reference states have their own freshly built negative controls.

## Scope, checks and final debt

The production remediation is limited to the two existing lower files. It adds concrete private role transport and a decoded value beside the retained lexical value. No public signature, trait, generic, module, crate, flag, dependency, Source authority, allowance or credit constant changes. The HLD04 amendment states the same actual-role and URI-preservation boundaries. The canonical Q96/Q97 amendment remains verbatim in the worker plan, and the feature remains approved/in-progress.

All six current scoped gates have authenticated actual0 results: affected `rdocx-oxml` and `rdocx` all-target/all-feature check and strict Clippy, workspace formatting check, prose,26 adapters and diff check. Their complete358 input set matches restored source. Later factual metadata checks are separately successful. I freshly observed `git diff --check` succeeding. No broad suite was repeated in this review.

Baseline49 remains unchanged at `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`. No sample generation, baseline write or fresh harness execution occurred. The only reviewed intentional sample deltas remain feature_showcase four tabs plus three borders and report one border. The historical literal checker1 remains separate from final expected-delta accounting.

A11 whole libraries/integration/regression, integrated Source/resource/schema/risk qualification, installed bindings/Python, CLI/WASM, native Word16.115, hash49, hosted CI, three-host SemVer, RSS/timing and final verify/review/delivery remain pending. F354/F355/F357 keep their separate acceptance. A clean microscope does not supply those outcomes or authorize a final completion claim.

## Not found and ownership

Correctness and contract: zero new findings after tracing all four role-bearing replay calls and both selector representations. Panics/errors: zero new untrusted-input panic or changed namespace-refusal finding. OOXML: zero new child-order, expanded-name or unrelated-producer-byte finding. Authority/accounting/cache: zero new source-credit, owner, publication or cache change found. Structure/API: zero new finding. Tests/provenance: zero new finding after per-boundary assertions, artifact authentication and negative replays. HLD/prose: zero new finding in the bounded impact edits.

Immediately before this report, all5001 tracked input hashes and358 compile hashes remained unchanged, the working diff retained its frozen hash and baseline49 remained byte-exact. Pass1 remains unchanged. Only this designated review file was written. Review ended and all worker ownership returns to the INT. No remediation, preparation, status change, commit or selfapproval follows this pass.
