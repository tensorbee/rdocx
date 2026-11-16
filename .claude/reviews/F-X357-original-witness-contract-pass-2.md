# F-X357, original witness contract, pass 2

**Reviewer:** Actual Codex agent `/root/contract_362_fresh`, the same independent nonauthor as pass1. I did not implement the original mechanism, D1/D2 regressions, remediation or resource tests. Prior F362 reviews do not constitute F357 authorship.

**Reviewed:** D1/D2/S1 remediation in the frozen private styles.rs, 213 added and 53 removed lines against tests2styles85b994d5. This is the bounded original-witness mechanism and resource reassessment, not full F357 contract approval or its formal microscope/LOCAL gate.

**Verdict:** 1 defect, 0 smells, 0 nitpicks. D1 remains open on the failure-continuation case below. D2 and S1 are resolved within this bounded scope.

## Authenticated inputs

The supplied clean canonical prefix is 57353d8872ccee519524a249b722cd646495f563 on sprint/s96.1. Frozen INPUTS is `/private/tmp/s961-f357-witness-review-input2/INPUTS.json`, SHA-256 7d3a93da56f48443763e02ffc0187517652f71cd6c71325fc4317b500246c928. All 10437 pinned path hashes independently matched before inspection and immediately before writing this report, without drift.

Read prior report60f280a9, canonical plan/progress and their chronological remediation rulings, the tests2 qualification boundary, source-only product1 and executed product2 handovers. Independently normalized the actual files-object manifests and authenticated all hashes and sizes: product1 has24members, manifest1d9b29bba049aad7144813dc13c581392bbf41f1e1506a2ffbf5c93eeb29ba35, and product2 has143members, manifestd0b6f6ad20d3830a4849542b0ac42d1f388c2d2fefb4271564e042101bfa7ea6. An initial review metadata reader assumed list entries inside that files object and stopped without writing or executing anything. Correct schema normalization then authenticated both complete packets.

Actual private tree is `/private/tmp/s961-f357-current-tests1/tree`, current styles SHA-256 0af31b3fc477f7add1cfa112dae5a00a338629802921f38f309033db5ba5256e. I compared all5018 before-catalog tracked hashes with the current tree. Only styles.rs differs. Tableeb1a8d91, pPr9e170a42 and the previously qualified run-properties/borders sources remain unchanged. All old37 plus D1/D2 test bodies through their existing end marker independently compare byte-exact. The only appended tests are the two disclosed storage/failure functions.

All six attributed patches independently reproduce their entire afterimages in memory, including D1, D2, S1, the separately disclosed failed-decoder supplement, the appended tests and the complete change. Intermediate construction snapshots are not executed producers. The sole canonical design remains draft.

## Defects

### D1, a later sibling revives authority after an ordinary decoder failure

`/private/tmp/s961-f357-current-tests1/tree/crates/rdocx-oxml/src/styles.rs:1222`

The failed-decoder supplement clears last and last_eligible when a newly Word scalar cannot decode. That retirement is temporary. A later valid sibling sets last_eligible again at styles.rs:1224 and replaces last at1233. Owner close at1192 through1193 can then retarget the original certificate to that later sibling if its value equals the original value. No state retains the fact that the ordinary owner reader already failed.

A source-backed continuation of the admitted D1 conditional-cell fixture has these siblings under the same proved tcPr:

```xml
<w:tcW xmlns:w="W" w:w="240" slot="early"/>
<r:tcW xmlns:w="W" r:w="invalid" slot="bad"></r:tcW>
<r:tcW xmlns:w="W" r:w="240" slot="late"/>
```

Here W denotes the Word namespace URI. Initially r inherits the canonical relationships URI. Both r nodes are foreign, the actual original width is240, and the earlier Empty owns the existing width certificate. Preserve the recognized conditional region and its unchanged raw projection, then supply the same root-only Some publication used by the D1 regression, changing r to Word. Omit type on these widths so the actual ordinary default is dxa and no type-text coordinate issue is needed for the discriminator.

The real reader does not reach the final Empty. Its Start branch propagates parse_property_element failure at `/private/tmp/s961-f357-current-tests1/tree/crates/rdocx-oxml/src/table.rs:2183`. That function calls the actual width decoder with question-mark propagation at table.rs:2221. The width decoder rejects the invalid numeric attribute at table.rs:622 through parse_integer_measurement, whose explicit non-digit error is at `/private/tmp/s961-f357-current-tests1/tree/crates/rdocx-oxml/src/properties.rs:562`.

The metadata scan instead converts that error to None at styles.rs:962, clears temporary LAST at1222, continues to the final equal Empty and restores eligible LAST. The final Empty was foreign in the original snapshot and is unreachable in the actual final ordinary read. Retargeting the earlier proof into it can permit deletion of its redundant xmlns:w. That invents successful selected-owner authority after an actual reader failure, contrary to the bounded original-witness contract.

This is a static, unexecuted counterexample. No new runtime RED, Native reachability, public ingress or value-corruption claim is made. The current sixteen D1 rows cover valid unequal/equal Start assignments, unchanged/local/nonWord contexts and four fixed-facade refusals. They do not put a failing newly qualified assignment before a later valid sibling.

Keep failed ordinary-read qualification invalid for the affected owner proof domain through owner close, so later siblings cannot restore authority after that failure. Preserve conservative bytes and the existing pending metadata result seam. Do not turn this into an early public XML validation error. Add an actual retained-producer regression that independently reaches the real decoder error and compares complete omission bytes, with a compatible successful sequence and unchanged/local-rebinding controls. D1 retains its original identifier because ordinary assignment and certificate authority still diverge in the same path.

## D2 closure

At private styles.rs:1085 the new outer styles/docDefaults slot participates in the real LAST group machinery. The compact Styles variant holds exactly that slot at1006, with its slot8 mapping at1056. Group close records the final qualified wrapper at1237 through1243. Closing the styles owner invalidates the exact old recorded subtree through end_index at1200 through1201. Root-only Some coordinate separation and exact parent identity remain in use.

The defaults witness is not ClosedBold, so equal or Empty opaque replacements do not enter the restricted promotion branch at1202. No new defaults or descendant authority is manufactured. The unchanged sixteen D2 rows assert the actual public-model extra_xml producer, real final parser selection, physical parent/binding premises and independent full expected bytes. Unequal, equal and Empty Word replacements now preserve the entire superseded subtree, while None, unchanged, nonWord and local-rebinding controls retain the intended omissions. No remaining D2 finding was established.

## S1 closure and costs

Geometry and namespace unwind now use the compact StylesFinalFrame at994. Dense scalar/group state resides in the concrete StylesFinalSlots owner enum at1005, in a separate fallibly reserved LIFO owner stack. Each frame carries only its optional owner index. Owner pop checks both index and exact frame depth at1185 through1187. Pending scalar values live in the immediate owner, are installed once at1140 through1141 and taken at1213 through1214. Nested opaque events cannot overwrite that pending immediate child.

Owner construction at1116 requires the immediate eligible parent. Only the actual consuming root position may start styles grammar at1117 through1119. Modeled-looking nested styles cannot restart grammar inside an opaque subtree. Conditional owner classification uses actual qualified type attributes and the existing finite TableStyleRegion decoder at1062, with unknown old/new regions excluded at1120. No general unknown-layer promotion is introduced. I also traced new-versus-old namespace participation and final header blocking, rather than treating recognized local names alone as authority.

The actual target observations are frame88, owner2016, slots enum1888 and pending112 bytes. The enum maximum still determines every owner-capacity element. Six generic/modeled-looking opaque depth0/8/32 rows have constant owner constructions3, high-water3, capacity4 and backing8064bytes. Compact geometry high-water4/10/34 and capacities4/16/64 grow with opaque depth. A scalar leaf has no dense owner. These source and actual execution observations close the per-opaque-depth dense storage smell. They do not claim constant total memory, zero allocation, RSS or timing acceptance.

Both namespace maps and their URI/key strings, undo, compact geometry, owner capacity, root/deletion metadata and ordinary decoder allocations retain real costs and simultaneous lifetimes. The new stacks reserve before push at1145/1153 in test and1148/1156 in ordinary code. In-place O(RlogR) root sorting and exact original-parent reindexing remain unchanged. No hidden parallel index catalog, model clone, new module, trait, generic or public signature was added. No remaining structural smell was established.

## Retained execution and error-order evidence

Actual scoped lower check and one lib no-run build waited0. The preserved fresh:false artifact is2adae55a9da2730b819902f431ee4e05a00bf0007d1d2662bd9d2a353d9dfcb3, with opt1/debug2, assertions and overflow checks enabled, features empty and34dependency outputs. Archived artifact bytes were read for authentication. No executable was run and no target output was modified by this reviewer.

I independently checked all31 actual command/result/primary/final receipt identities, waits, source guards and stdout/stderr hashes. PID/PPID/PGID/UID match the recorded process identity, with actual kernel PGID available. All waits are0 without timeout. Twenty-one fast-exit cwd observations remain unavailable, not fabricated. Positive membership is41. Eleven named groups, old30 and eight separately listed affected controls pass at their recorded source/artifact boundary. This is the scoped subset, not a full crate or Native campaign.

D1 reports16PASS, comprising12 actual lower-plan rows and4 separately labelled existing facade refusals. The former unequal/equal Word Start failures are repaired on their exact unchanged assertions. D2 reports16PASS and repairs its three former failures. The original seven groups retain their4/10/23/4/16/7/12 row boundaries. The23table rows include observational and old-policy rows, not23 newly qualified owners. Earlier tests1 facade premise failures and qualified D1two/D2three REDs remain historical evidence rather than relabelled outcomes. The new D1 continuation above has not been executed.

Four reserve-failure cases reach real geometry/owner try_reserve sites10/11 at hits1/2. Request substitution to usizeMAX produces actual capacity-overflow failure with unchanged lengths/capacities, selected XML and pointer, using the existing error mapping. These are deterministic capacity-overflow observations, not environmental OOM, public reachability or all allocator-failure acceptance. The actual malformed retained-border row compares the old ordinary fragment/full-writer error and proves both new consuming stack sites are unreached. It establishes that admitted old error ordering, not every simultaneous first-error path.

## Other bounded checks and limits

Original immutable snapshot ownership, physical root geometry, exact original parents, root-only prefix/tail checks and shrink/grow rebasing remain unchanged. Height contributor spans, Top/edge rules and restricted complete closed-bold producer/model/emission predicates were traced through the compact slot mappings. I found no additional defect in those bounded paths beyond D1. Passing one equal scalar still does not authorize arbitrary RPr, PPr, raw-bearing layers or later mutable CT_Styles.

0 smells and0nitpicks. D2/S1 closure is not approval of all original-witness families. Complete165-family/general changed-layer eligibility, finite phases, full allocation/failure/error priority, current Native guarded port/API decision,15mutants, strict/formal independent/LOCAL and final Source/Word/schema/bindings/hash49/CI/SemVer/performance/sprint riders remain hard pending. Lower Some(r=Word) remains distinct from canonical Native r-shadow refusal and unperformed current Native q-supplier qualification. Those disclosed pending gates are not manufactured findings.

## Handback

Only this sole report was written. No Source, helper, temporary file, scratch, executable, target output, Git state, plan, status or evidence was changed. Active private362 and readonly353 outputs were excluded. All canonical/private review ownership returns to INT for separate remediation. The pass ends here, with no Source continuation, story approval or confirmation pass.
