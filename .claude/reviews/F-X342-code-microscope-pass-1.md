# F-X342, code microscope, pass 1

**Reviewer**: Codex `/root/contract_360_fresh`, independent nonauthor invoked by the INT under `/run-sprint`.
**Reviewed**: Frozen working diff on `work/f-x342-codex`, Base/HEAD `a76009fc92116a84a3e9ad875007984f50716237`. Seven files, 2654 insertions and 61 deletions.
**Verdict**: 2 defects, 0 smells, 0 nitpicks. Not ready for preparation or completion.

The findings below are actual static logic and contract gaps in the changed paths. Their additional concrete runtime challenges are UNEXECUTED. Existing immutable test replays are recorded separately and do not supply runtime outcomes for those new inputs. No remediation was performed.

## Defects

### D1, an emitted frame does not distinguish Publication from Source

`crates/rdocx-oxml/src/text.rs:30777`
`crates/rdocx-oxml/src/paragraph_properties.rs:1463`
`crates/rdocx-oxml/src/paragraph_properties.rs:2394`

The new helper decides whether to delete the retained Word declaration from the presence and namespace of an emitted frame. It receives no write role. All four retained-property paths call it without testing their role. The positioned property writer still has the actual role at `paragraph_properties.rs:1440`, but drops that distinction before the replay call at `:1463`.

Source writers also install emitted frames. The concrete public path is `ScopedWordOperation::source_model_paragraph` at `crates/rdocx-oxml/src/document.rs:6403`, which invokes `write_xml_core_in` with Source at `:6431`. The paragraph writer clears inherited scope at `crates/rdocx-oxml/src/text.rs:22332`, then creates its own emitted paragraph scope at `:22373`. The retained properties are subsequently written with the same Source role at `:22431`. The initial scope clearing therefore does not establish the helper's asserted no-frame precondition when the property child is reached.

For a parsed paragraph with a retained child such as the following, that Source path reaches the same deletion branch as Publication:

```xml
<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:pPr>
    <w:opaque xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" producer="keep"><w:payload/></w:opaque>
  </w:pPr>
  <w:r><w:t>text</w:t></w:r>
</w:p>
```

This is a source-path proof: the paragraph frame exists, its Word binding is canonical, the retained root is `w:opaque`, and its target declaration decodes to the canonical URI. The helper consequently removes that declaration rather than preserving the entire Source child. An unknown retained child uses the final raw branch at `paragraph_properties.rs:2394`. Selected border and tabs carriers use the same helper at `:2364` and `:2379`.

The approved contract limits the change to Publication and explicitly retains Source fragments as unchanged consumers at `.claude/plans/F-X342-design.md:102`. The new Source test at `crates/rdocx-oxml/src/text.rs:51359` clears the frame and calls the property writer directly at `:51379`. It never constructs the paragraph-owned Source frame that the real caller creates, so its passing result and the K4 direct failure do not cover this route.

Recommendation: preserve the actual write-role distinction through retained-property replay and apply the deletion only to the intended Publication path. Add a regression through the real frozen-input `source_model_paragraph` route, plus a nested Source paragraph caller, asserting complete opaque/tabs/border child bytes including their own declarations. Keep the intended Publication deletion and foreign-binding controls. No malformed output, work-budget increase or authority bypass is claimed from this finding. The concrete new Source runtime challenge remains UNEXECUTED.

### D2, the held-binding comparison mixes URI identity with raw lexical spelling

`crates/rdocx-oxml/src/text.rs:11295`

The held scope contains decoded namespace URIs: emitted scope installation calls `raw_namespace_declarations`, whose value is decoded and normalized at `crates/rdocx-oxml/src/text.rs:30858`. The compared `value`, however, comes from the unescaped `attribute.value` at `:11204`. Source-local drawing namespace records deliberately preserve character references at `:10658` and override the earlier lexical spelling at `:11209`.

There is an already admitted concrete carrier for this state. `fx211_local_vs_inherited_namespace_records_preserve_positions_and_lexical_scope` at `crates/rdocx-oxml/src/text.rs:37936` parses a retained inline drawing with a run-local `xmlns:x="urn:lexical&#x2F;producer"` and an `x:opaque` descendant. It verifies the local record and retained lexical spelling. Place that same run beneath an emitted part binding `x` to `urn:lexical/producer`, with no intervening rebinding. The two values denote the same namespace, but the new comparison evaluates the decoded `urn:lexical/producer` against the raw `urn:lexical&#x2F;producer`. Those strings are unequal. The held check therefore fails for a binding the position already supplies, and the following fallback at `:11309` emits the raw local declaration when no root attribute has already supplied it.

This is the concrete provable comparison and reachability gap, not a freshly executed package observation. The supplied public corpus uses literal namespace URIs and does not combine that admitted local drawing carrier with an equivalent inherited URI spelled differently. The approved contract at `.claude/plans/F-X342-design.md:109` promises a declaration only when the emitted scope lacks the same prefix and namespace. It does not exempt character-reference spellings. No late restored owner is needed to trigger the unequal comparison, so F355's distinct final-scope debt does not cover it.

Recommendation: use the decoded binding identity for the held test while retaining the original lexical value for a declaration that must still be emitted. Add the admitted local retained drawing under equivalent literal, decimal and hexadecimal URI spellings, beside absent/different-binding controls. Observe the actual saved run and compare the ordinary and story publication consumers. Preserve necessary local declaration bytes and the existing standalone Source behavior. The additional public runtime challenge remains UNEXECUTED, and no changed expected hash or runtime failure is invented here.

## Smells

Zero smells found.

## Nitpicks

Zero nitpicks found.

## Authentication and scope

The root custody handover, original F342 handover, revision 3 handover, formal implementation handover, approved plan, both design reviews and progress record were read. AGENTS.md, CLAUDE.md, workflow, canonical commands and generated adapters were checked. The canonical risk, differential-testing, HLD and prose rules were applied. F342 is in-progress, its plan approved, and F320 is its completed predecessor. I authored neither the F342 design repair nor this implementation.

The implementation handover independently hashes to `d1efbad3f8960b36632f1b3dea11acb0698ad0be11052a52c8cba3d56f915501`. REVIEW-SOURCE.json hashes to `e462f24ac8c80013d34e06d7b31db07f2aa4a3a5361bcccafc265fc8a6100214`. The actual working diff matches `71b48409688df9836235d2918104fba97a6061aab1b2b8e57e0e3b14efe28656`.

Every entry in the 5001-path tracked manifest and the 358-input compile manifest matches the worker. Their manifest hashes are `20bad61b9255d48544002b8dba52f46cc7ecbdcd503715eb1a5c515539362e83` and `205ed0ec9135c9d7e45d210b5ada6d99468de509f5405b6a89b43c2b397662ef`. Every one of the 12127 files in FINAL-EVIDENCE-MANIFEST.json authenticates. That manifest hashes to `a8b47255b0a56df728469980748abf0f9fdf7d8017dae9f26c41c3a3b4e71345`. This includes retained source images, receipts, executed artifacts, semantic logs and dumped parts.

The lower production change matches the approved run-root check and surgical property helper, including all four retained-property paths. The remaining text.rs additions are the two direct tests. Native document.rs changes only the 18 approved F320 expected rows and their comment. No old whole provider file was substituted. The four provider expectation reconciliations concern only T1/T2 for w/ns0. The other 116 expectation blocks, all 40 original XML literals and all 32 order expectations remain unchanged. The complete current-provider vectors and the deletion-only proof stay separately attributable to their actual stages.

## Actual immutable replays

Before replay I inspected the selected test bodies and helpers for file writes. `RDOCX_FX342_DUMP`, the discovered optional corpus writer, was removed from the child environment. All output was captured in memory, with pinned Rust1.97.1 PATH, stack8388608, one test thread and PYTHONDONTWRITEBYTECODE=1. No new source, probe, executable, target or build was created.

| Retained artifact and selection | Independently observed outcome |
| --- | --- |
| Base public corpus120 | Assertion exit101. The retained complete output contains120 legs,1205 parts and32 order rows. |
| RESTORED public corpus120 | Exit0, same full membership. |
| Base public lexical/border group | Assertion exit101, all5 lexical and16 border tuples executed. |
| RESTORED public lexical/border group | Exit0, both tests pass. |
| RESTORED direct guard/Source group | Exit0,2 tests pass. Its Source test has the frame limitation in D1. |
| K1/K2/K3 public corpus | Each actual exit101, each reaches120 legs. Authenticated receipts retain the exact52/17/2 changed-leg sets. |
| K4 public corpus | Exit0,120 legs. No public kill is credited. |
| K4 direct group | Exit101,0 passed and2 failed. |
| B1 original public corpus | Exit0,120 legs. No original-corpus kill is credited. |
| B1 border-specific assertion | Exit101,16 tuples reached,4 required foreign-binding controls pass. The12 Word failures remain distinct. |

The initial Base API-port compilation failure is preserved and supplies no semantic RED. The actual replacement Base build succeeded before its asserting tests. The final restored public and direct artifacts came from actual successful rebuilds and their source manifests match the frozen compile inputs. The fixed-initial F320 results retain their unchanged production-prefix applicability, rather than being relabelled as a later full-input execution.

The authenticated part-comparison evidence retains1137 byte-equal parts and68 declaration-only changes across1205 parts, with every strip comparison equal. Its successful finite corpus does not cover the additional D1 and D2 states. The four corrected current TOC provider rows do not repin arbitrary failures or alter original inputs.

## Successful checks and remaining qualification

The six retained scoped gates report actual0 for affected-crate all-target/all-feature check and strict Clippy, workspace formatting check, prose,26 adapters and diff check. Their source inputs were restored exactly after mutation. The later metadata-only prose failure and correction remain separate. I freshly observed `git diff --check` succeeding. No new compile or broad suite was run.

The two reviewed intentional XML deltas remain feature_showcase four tabs plus three borders and report one border, with no other byte change permitted. Baseline49 remains byte-identical at `a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb`. No fresh hash harness, sample generation or baseline write occurred. An actual checker1 remains different from reviewed expected-delta accounting and a final successful gate.

A11 whole libraries/integration/regression, current integrated Source/resource/schema/risk checks, installed bindings and Python, CLI/WASM, native Word16.115, hash49, hosted CI, three-host SemVer, RSS/timing and final sprint verification/review remain pending. Historical whole-suite and renderer/environment debt stays historical. F354/F355/F357 retain their own acceptance. No new outside finding was registered or fixed by this review.

## Not found

Panics: zero new untrusted-input panic findings in the changed helper. Its attribute iteration and lexical bounds fail with errors before returning an edited result. Structure/API: zero new trait, generic, module, file, flag, public signature or dependency issue. Child order: zero new order finding in the retained replay merge paths. Producer preservation: zero additional finding beyond D1's Source-role boundary, with the intended surgical Publication deletion retaining unrelated attributes, payload and descendant declarations. Provenance: zero new artifact/source attribution finding after authentication. HLD/prose: zero additional finding in the approved bounded impact edits.

Immediately before this report, both tracked and compile source guards still matched, the full working diff retained its frozen hash, and baseline49 remained unchanged. Only this designated review file was written. The held worktrees were not accessed. Review pass ended, all worker ownership returns to the INT. No preparation, selfapproval or remediation follows this report.
