# F-X344, independent composition review, pass 1

**Reviewer**: Codex agent /root/contract_334, actual nonauthor of the F344 importer, tests and reconciliation. I authored the earlier F370 repair, which is already in the reviewed prefix and explicitly excluded from this incremental audit. Its independent implementation review304605e1 is consumed as prior evidence. Exact preservation comparisons below are not a self-review or a new clean F370 verdict.
**Reviewed**: Fresh-authored F344 working diff against composition Base and HEAD5f1c82145ab908edfe7724d7eb83722ce4229ba0, branch work/f-x344-codex. Three files,1304 added and42 removed lines. Original claim Base116b688c924f7f6114961320d9efe57944e3cb99 and all historical evidence retain their separate identities.
**Verdict**: 1 defect, 0 smells, 1 nitpick. Reconciliation preservation passes. Current composed runtime is unexecuted, and this is not the full implementation microscope, semantic GREEN, approval or LOCAL qualification.

## Defects

### D1, both new file-route tests recursively clean an unrestricted temporary directory

`crates/rdocx/src/html.rs:6808`, `:6834` and `crates/rdocx/tests/regression_test.rs:423781`, `:423814`, in the frozen F344 worker.

The image test creates a PID-named rdocx-f344-image directory beneath std::env::temp_dir, then removes the entire directory recursively. The regression file-route test does the same with rdocx-f344-file. Neither code path restricts its root to the standing permitted recursive-cleanup prefixes /private/tmp/s961-* or /private/tmp/rdocx-s961-*. The retained BASE configuration does not pin TMPDIR to one of those roots. With the ordinary system temporary directory, these new tests can therefore execute prohibited recursive cleanup. A specially chosen runner TMPDIR would not make the test's unguarded ordinary invocation conform. This finding concerns the new F344 cleanup paths only, not unrelated inherited cleanup or an allegation of observed user-data loss.

The bounded correction is to remove exactly the files this test creates, then remove the directory nonrecursively. The image test owns input.md and pixel.png. The file-route test owns input.md. Keep all input, mark, image, refusal, template and byte-preservation assertions unchanged. No product behavior or new API is needed. This is one in-scope F344 finding covering both callers, not a new outside product story.

## Smells

0 found in the bounded composition audit.

## Nitpicks

### N1, the moved A12 pin still describes the predecessor's opposite result

`crates/rdocx/tests/regression_test.rs:407104`, `:407108`, `:407125` and `:407132`, in the frozen F344 worker.

The retained explanation says the second a loses bold and the tags produce diagnostics. The newly reconciled F344 assertions immediately below require that a to stay bold and the dropped-tag count to be0. Reconcile the comment with this intentional F344 pin change, retaining the literal input and actual assertions. This is explanatory text only and supplies no runtime credit.

## Authentication and exact composition boundary

Read the approved complete F344 contract8e13febb, its A1-A9/M1-M13/P1-P15 and14-space inventory, triage24814633, F370 approved contract and actual independent microscope304605e10f568b0389a45e345d3b2cc078b686f77e995be814c4191b18c7c998, canonical WORKFLOW and microscope command. The earlier F344 writer-gap finding is independently owned and no F370 repair is included in this incremental diff.

Authenticated HANDOVER3f3438b8c4846b71bd1d92ed6b3ccc60cb177e2e43377ec8b6b953a14b729cfc and MANIFEST411d9fff02145c97196275bef89b2f03edb168be80e25946b7083c88314f642e. All38 packet members and all5048 frozen worker tracked inputs match, zero mismatches. FINAL-TRACKED is fd7fedb1f1afdbe9ec48da3888d013f9dd5534f91f9bef9b33feef41a0a167a1. The actual git working diff is byte-identical to COMPOSED.patch4942aaf6d6a960c2f1495507bc27daa329a8b1dd3549b15ef21dce45a80ba5b7. Only html.rs, regression_test.rs and HLD10 differ from the composition prefix.

Final importer801cba3d97a53d2aeb6bf0f51ecc1827a7a81a4dcfb50511ace20df4b70a52d4 is byte-identical to preserved precomposition F344. Writer9cbd2e4ee8f7e07fbbd0911783c7c339bdee6012eeb23138a69e7ac2407f164d is unchanged from the canonical prefix. Regressionaeb6da417cea252008a1eee09ea7bbb4fd09f957c9b3c955dc7912111c98b53b and HLDbc7c23940aae47ddd31902547a95a69b89b7af62aa213656e3fd44a69687a13b match the packet and worker.

Independently reconstructed both complete regression inverses in memory, rather than accepting the author's proof booleans. Removing only the152-line F344 import extension, two A12 assertion changes and exact609-line suffix recovers the entire canonical5f1 file. Removing only the inherited F370 diagnostic block, its two exact-form pin updates and Native7 test recovers the entire precomposition corpus3 file. The complete F344 extension and suffix are also independently byte-equal before and after composition. All22800 original fixtures/nonwhite vectors, strict empty-output/refusal classification, Native14 tuples/full expectations and inherited provider tests survive this reconciliation. This compares bytes and ownership boundaries, not correctness of my excluded F370 code.

Independently removed the two F344 HLD additions and recovered the entire canonical5f1 HLD10 file exactly. The complete inherited gap/internal-core/code clause remains unchanged. F344 adds only its six-tag/container/priority/resource description and recognition sentence. No final-debt waiver or third writer form adjustment is introduced.

## Preservation and normal fast-forward

Both private and durable precomposition8-file preservation manifests independently authenticate as f114fc5bcafad38438c1fe6feb446166af0ebf54c7dc63cbc7f9251d94062623. The preserved dirty binary diff, complete three dirty files,5036 tracked hash catalog, ignored progress and owned triage report remain available. Original claim-base copies independently match Git objects at116b688c. That commit is an actual ancestor of5f1.

GIT-TRANSITION records only restoration of the three backed-up dirty paths and ordinary merge --ff-only to exact5f1, both child0. The colliding owned untracked triage report was preserved and replaced by its identical incoming tracked copy. Private apply-check/three-way conflicts remain evidence, not installed conflict markers or claimed product failures. The expensive read-only comparison stop is explicitly historical process provenance, not semantic RED. The approved plan comes from the exact composition prefix instead of overwriting it with the older worker plan. No forced history action is evidenced.

## Semantic and execution boundaries retained

The importer retains the exact six byte-identical InlineHtml mapping, original scan guards before diagnostic work, per-actual-container opening stack, matched Start/End conversion and admitted-prefix cut-versus-EOF arbitration. These are the existing F344 implementation being carried forward, not a newly executed or fully reviewed implementation gate here. Original public options/file/image/template and downstream output/DOM/combined-diagnostic paths remain required by the contract.

The335 extension still compares original nonwhite vectors and separately classifies actual written or pinned-parser-projected VT provenance. It preserves ordinary unknown errors as failures, requires exact code_point11 and /word/document.xml for refusal controls, and allows empty accepted output only for an empty original expected character vector with zero diagnostics. No540-row family waiver or original-character replacement appears in the incremental reconciliation. The Native14 suffix still collects every row independently and preserves full text/marks, including registered plain gaps. Neither group is a substitute for the full14 spaces or both external readers.

Old corpus3 observations22380 accepts/420 refusal controls and corpus2 Native14 observations11PASS/3Q104 failures remain attributed to their original source/artifacts. No new composed result is inferred from those counts or from F370's separate clean review. Current composed cases must actually execute after normal remediation and authorization. Nine meaningful F344 mutations/restoration, refreshed scoped checks, full nonauthor implementation microscope and integrated genuine LOCAL qualification remain pending. Final14 actual producers/both readers/Native import-reexport, samples/hash49, installed bindings/CLI/Word/schema/Source/resources/SemVer/CI/F286/RSS/fullverify/review/delivery remain due.

## Review limits and handback

No Source, fixes, formatting, Cargo, executable replay, process/target action, packet/seal, progress, plan/status, approval, commit or preparation mutation occurred. Only this designated canonical review report was written. No additional composition-preservation defect was found. This nonzero pass returns D1 and N1 to INT for a distinct normal remediation phase, with no automatic source continuation. Review ENDED and canonical report ownership returned.
