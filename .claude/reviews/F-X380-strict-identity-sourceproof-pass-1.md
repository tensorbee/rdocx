# F-X380 strict Native/Python identity source proof, pass 1

Verdict: **1 defect, 0 smells, 0 nitpicks**. The proposed strict image is not ready for adoption. A real pre-snapshot model mutation invalidates the claimed Normal identity map and full Gp equality.

## Authentication, operands and independence

HANDOVER authenticates as `2d885490e9259896005166902c28ffd74dcb80f61ba5a905e117f3d59b7d5a74`. All six payloads authenticate against `.claude/scratch/F-X380-strict-identity-sourceproof1-20261129/MANIFEST.json`, SHA-256 `2581ef0a482db43dadc8eff21adf8a0e23dde56bded06a9cc8f314f7d275d343`. All12 source pins match actual bytes. All eight censused synthetic packages and every listed ZIP member authenticate against the pinned INPUTS manifest and census. C-EQUIV's raw styles and numbering members really are equal. That establishes input equality, not equality of later transformed operands.

The Native driver uses the same General route as the public binding: byte-opened host/donor, source Body0/end/false and for_insert_document. Compare `.claude/scratch/F-X380-python-local-prep3-20261129/NATIVE-ADDED.rs:61` with `crates/rdocx-py/src/document.rs:14491`. The binding creates its fragment and staging candidate before General import. This is not Rust body-only insert_document and not a private Source/template route. The driver additionally retains its own preliminary ordinary serialization checks. Neither that difference nor an imagined policy mismatch explains away the deterministic mutation identified below.

I did not author this proposal or the Native/Python fixture. My earlier role was independent review of the driver and linked-source candidates. Only this review file is written. No product code, source-proof script, Native/Python action, output package or private donor was executed or opened.

## Defect

### D1, the proof omits source-default demotion before original_inputs

`.claude/scratch/F-X380-strict-identity-sourceproof1-20261129/SOURCE-PROOF.md:27` claims that Normal remains default with identical complete parsed values and an identity P map. The following reasoning at `:29` and `:31` then claims Gp's basedOn remains Normal and its full comparison value equals the host. These are not the actual operands. The same unsupported assertion is frozen into `C-EQUIV-COMPLETE-STYLE-TERMS.json`'s completed_P_map_for_basedOn and `PROPOSED-STRICT-IMAGE.json:386`'s source-closed predicate.

The actual ordering is concrete:

1. `.claude/scratch/F-X380-product1-20261129/document.rs.controls10:1444` enables preserve_source_effective_defaults for this public policy, including explicit reuse.
2. General import calls prepare_fragment_body_effective_defaults before taking original_inputs at frozen `field.rs.controls10:6352` and `:6418`.
3. That preparer explicitly clears is_default on EVERY paragraph style at `field.rs.controls10:6272`. It does so even with no docDefaults or explicit font values. It preserves the destination default by making each prepared paragraph name its source default explicitly. Normal is therefore no longer the same complete source value as host Normal at this point.
4. P collision planning at `field.rs.controls10:6446` compares the demoted source Normal with the still-default host Normal. CT_Style full equality includes is_default. The source-default reuse exception at `:10662` also cannot apply to the now-false flag. The used-name allocator at `:10672` therefore supplies the source's renamed key, rather than the assumed identity. The pinned input census contains no preoccupied NormalMerge1 competitor.
5. S deliberately starts from the original-input definitions, but those were retained AFTER demotion. It projects the actual completed P map through based_on/next/link at `field.rs.controls10:8758`. Gp's typed based_on is therefore changed from the host's Normal. Its full comparison fails independently of any raw-preservation normalization. The source_num_id is absent, so the numeric projection fallback at `:10655` cannot hide that unequal style.

This source chain resolves the counterexample without learning a replacement oracle from output. The actual same-input DATA record at `.claude/scratch/F-X380-combined-linked-python-runtime1-20261129/BODY-2.stdout:27` identifies C-EQUIV/reuse, the admitted Body0/end/false route and Ok result, then records GpMerge1/Gr/Gt and7/40 at `:30`. It contradicts the proposed full-Gp reuse, but the mutation above supplies the causal explanation. It is not evidence that full CT_Style equality should be replaced with typed-only equality or that any particular future strict expected vector is now approved.

Normal demotion applies across the six General positives, not only C-EQUIV. G-H/G-F style IDs absent from the host and C-RENAME's explicit no-reuse policy have independent allocation branches, so their selected-style ID predictions are not refuted merely by this finding. Their prepared main/default dependency and inherited basedOn descriptions still need to use the actual P map. SOURCE-PROOF `:33` repeats the false Normal identity statement for them.

The normal remediation is a successor analytical proposal that carries the effective-default transformation through the complete P map and S comparison, and reconciles every affected complete style term, dependency and selected identity. Preserve raw parsed equality as an initial premise only. Do not copy the DATA output into an expected vector, normalize away preservation fields, change product policy or infer intended identity from successful resolution.

## Other strict facts assessed

Policy selection itself is correct: for_insert_document enables effective-default preservation, leaves native_body_only false, and omitted policy disables numeric reuse. Explicit reuse and rename remain distinct. Missing docDefaults/font leaves do not disable the paragraph-style demotion. This distinction is precisely where the proposal's otherwise correct policy account fails.

The numeric comparison is a different predicate. Frozen `document.rs.controls10:10729` and `:10744` compare actual owned XML after neutralizing instance/abstract IDs as described. The input numbering operands contain no style links and the selected main/Normal has no numPr. The real S reservation path at `:54433` uses those comparisons or checked identity allocation. The census supplies equal C-EQUIV numbering members, and the0/1 versus41/8 reservation reasoning is independent of the defective Gp equality claim. This review finds no separate contradiction in that finite numeric argument. It does not execute the serializer or certify an installed strict result.

The physical story rule is also separate. Frozen `field.rs.controls10:10272` rejects equivalent-leaf reuse when the source has its own relationships. The censused selected H/F has that real own relationship. `document.rs.controls10:7782` allocates occupied full stems with -merge-N. Equal no-own-relationship leaves and differing main payloads then follow the distinct related-reuse policy. The proposed separate physical owners are not globalized merely because they share rIdSame.

Qualified relationship scanning at `field.rs.controls10:12490` follows source XML order. Checked allocation at `document.rs.controls10:7492` uses each actual owner's occupied numeric IDs. The censused nonnumeric originals, existing bundles, selected H/F-before-hyperlink input order and pending relationship treatment support the proposed allocation argument. No separate wrong rId/part prediction was established in this affected assessment. Strict publication/canonicalization and saved/reopened physical identity remain actual future gates, not facts proved by ordinary DATA body success.

The three refusal messages, Other-to-RdocxError mapping and candidate/host/donor atomicity retain the independently reviewed DATA driver predicates. No successful identity is proposed for a refusal. Installed return/held/fresh/empty/bool behavior remains prospective and must use the actual binding transaction, rather than substitute Native Arc checks.

## Remaining predicates and limits

The claim that no finite identity predicate remains unbound at SOURCE-PROOF `:65` is not supported while D1 remains. Root has adopted no strict literal. The corrected complete P/S style image, its full preservation operands, strict Native assertion carrier and installed interpreter/wheel/extension/source linkage remain pending. Earlier DATA outputs remain DATA_ONLY and provide no retroactive LOCAL or provider/F374 credit.

No product or fixture defect is inferred merely from the observed rename. This finding belongs to the proposed source proof and oracle readiness. No product, scratch, status, target or canonical contract was changed. No held tree or private package was inspected. Review ends here.
