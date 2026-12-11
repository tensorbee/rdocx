# F-X387 Q1696 Source29 applied source pass 1

Independent affected-source review. Author is f407. This reviewer authored no F387 product. Findings: 1 defect, 0 smells, 0 nitpicks. No source, plan, scratch, progress, target or runtime changes were made. This is an applied-mechanism pass, not the outstanding full working review or execution gate.

## Custody and scope

Authenticated all22 members of `.claude/scratch/F-X387-Q1696-source29-20261130/MANIFEST.json`, SHA-256cd0bd69bb274ea854fcae841117a621e252855d965847c3f747b6baaa719d0c1. Current worker comparison is3699335 bytes,35c8a1fbef4236e68075f3744c5c2d6650e009eca89532ae82f928efede8d9b6. Current progress ise01443f24418a72350f6a80d9b6badcf310844ad63d4efdc3592bc79c03b2ba1. Worker HEAD remainsbef4ff6611bfc0061a78ea66673a30f44b55496e on work/f-x387-codex. Source citations below refer to that worker's `crates/rdocx/src/comparison.rs`.

Matched actual worker bytes against all7109 tracked inputs,355 source inputs and30 configuration inputs. Only comparison.rs differs in the before/after tracked maps. Canonical plan d194faa317681ebffd91176c2cfb290d7c55025077d8dbe5b586984eede25022 and historical worker plan679d0b98 authenticate. The canonical amendment, including Q1698/Q1699, controls this applied mechanism. Historical679d does not substitute for it.

Replayed all36 exact inverse operations in memory to Source28 comparison98f82b62. Replayed FROM-PERMANENT.patch to the current complete source. The mechanism/test patch has22 hunks,1067 additions and16 removals against the permanent predecessor. The complete Source28-owned patch has27 hunks,1075 additions and115 removals, including the narrow Source25-28 diagnostic removal. Removing the exact four-function new block restores the complete old permanent test module, SHA-25676244d23642f5b07b6e5b635bf32f4121c1976d2cf98786324c01a4faa91f758. All105 work fields, TLS initializer and complete pre-reconciler prefix remain byte-exact against that permanent predecessor.

## Defect

### D1. Failed physical-proof mapping omits already incurred constructor-original copy work

At `comparison.rs:12972`, the new `control_physical_proof` obtains an owned constructor original. The producer branch of `control_original` at `comparison.rs:12876` clones the `FieldControlOriginal`, including its path and ordered opening-source vectors. This copy has occurred before either the full interval mapping at `comparison.rs:12987` or any opening mapping at `comparison.rs:12992` can return None.

The new observations for that clone's path and allocated vector storage occur only at `comparison.rs:13001` through line13007, after all those fallible mappings succeed. An unmappable full interval or a later unmappable opening therefore drops a genuinely copied original while omitting its `metadata_path_entries` and `metadata_context_storage_bytes` observations. Existing `selected_range` projection-visit accounting does not account for those separate copied vectors. No other observer at the producer clone supplies the omitted measurements.

This is directly material to the selected negative and resource contract. `.claude/plans/F-X387-design.md:4535` requires actual mapping and failed-prefix visits, and line4543 explicitly requires failed-prefix allocations. Missing/masked/out-of-view proof must still refuse correspondence, but that refusal cannot erase the cost already incurred. The new helper is used during owner-index construction, root/owner verification, canonical collection and reconciliation, so the omission is not confined to a test-only helper.

Record the clone's actual copy/storage when it occurs, independently of subsequent proof success. A meaningful control should start with genuinely captured constructor evidence, reach a mapping refusal after that clone and distinguish the actual copied prefix from a refusal before the clone. Do not derive an expected allowance from a failed total or weaken the mapping refusal. No fix was applied in this pass.

## Applied mechanism assessment

The new private carriers at `comparison.rs:11112` and `comparison.rs:11119` retain actual source metadata and physical input Arcs, not copied XML, a model pointer or a new Source. Their manual clones observe added Arc/domain storage. Site and display-observation clones retain their new owned vectors. No public interface, module, trait, feature or generic framework was added.

The existing display reader now records result-entry depth and ordinal at simple entry and complex separate, preserving the old reader and Results. Its SDT observation at `comparison.rs:16004` derives local domains from the active result-owner stack with checked ordinal subtraction. An instruction-phase ancestor prevents a cached-result permission path. The ordinal stack retains its initialized root frame. No new parser or source getter supplies this geometry.

Qualification at `comparison.rs:14958` retains old aggregate proof before attempting logical bindings. It validates each owner's actual occurrence, association, role0, story, owner path, slot, ancestry, bounds, parent scope, own map and physical input. It requires the same retained physical Arc and parser arena, rather than equality of root and child projections. Each encountered owner's original-control index is built from complete constructor originals once within that qualification. Duplicate originals refuse that proposed index. Full and ordered opening intervals are independently mapped for root and owner and compared with all four payload pieces. A failed added attempt does not delete or salvage the old aggregate site.

The canonical collector at `comparison.rs:17045` runs only after actual SourceMetadata facts exist. It obtains direct records and actual cell vectors, requires equal site/cell cardinality and exact record indices, and retains the aggregate domain/cursor/width/cell. The table uses complete originals and retained metadata-Arc selectors. Those selectors locate owned evidence only. Candidate filtering still verifies physical intervals, physical Arc, actual record and exact local domain. A second matching candidate refuses instead of choosing by order. Cached observations retain their own source metadata and run/core tuple. A missing canonical binding preserves the specific pending condition at `comparison.rs:17221` without clearing earlier pending reasons.

The edited publication endpoint checks now include original/edited association roles0/1 at `comparison.rs:9436`. Canonical control indexing at `comparison.rs:9251` validates inspection0, actual physical input and both source proofs. Nested direct admission at `comparison.rs:9714` requires exact logical owner, part identity, local domain, constructor original and mapped opening intervals. It does not waive an ancestor path mismatch or rewrite a claim. Ordinary exact ownership retains its prior meaning.

Every indexed display replacement keeps its own site domain. Only the metadata destination at `comparison.rs:9751` uses the canonical aggregate domain and tuple. Actual old-cell contents remain checked, and direct permission, nonempty representations and exactly one actual GuardItem/cell remain separate obligations. Distinct cells and conflicting proposed metadata replacements retain refusal before staged commit. SourceMetadata::run and qualified_channels remain unchanged, so this bridge creates no parallel facts tree or default-tuple authority.

No additional functional, panic, namespace, OOXML-custody or structural defect was established in this bounded mechanism. The new checks remain additive Option declines after old aggregate qualification. Existing fallible writer/reader Results and final staged mutation are retained. D1 prevents claiming complete actual work/failure-prefix closure.

## New controls and remaining evidence

The four added functions use the existing genuine capture helper at `comparison.rs:42913`, which binds the actual package physical input, model and executing body inventory. They do not start from handcrafted all-true Source records.

- `comparison.rs:42947` checks a real cached owner, distinct root/child views, identical selected physical proof, exactly two display representations and one existing canonical cell, plus unchanged input model/package.
- `comparison.rs:43033` exercises thirteen damaged partners: inspection1, association disagreement, equal-byte foreign physical Arc, missing record, substituted parent map, wrong path/slot/story, pending projection, foreign arena, incomplete constructor, wrong hash and ancestry mismatch. The real aggregate site must remain while nested permission disappears.
- `comparison.rs:43151` uses preceding and enclosing containers at one/two cached depths. Literal local-domain checks distinguish aggregate depth/ordinal from each actual owner, including the deepest owner.
- `comparison.rs:43225` obtains the policy from actual compare_field_xml publication, checks a healthy reconciliation, damaged original/edited endpoint roles and association roles, a different already-real canonical cell and conflicting replacement policies. Refusals compare pre/post normalized state for atomicity.

These assertions are uncompiled and unrun. They do not qualify all required view-bound, resource or lifecycle cases, nor do they establish the earlier cached qualifier frontier. The unchanged original Mixed fixture still must complete its original diagnostics, Accept/Reject and save/reopen tail. The four controls contain no failed-proof copy observation that closes D1. Every plan-named remaining control and full source/resource gate stays due.

Source28's actual root-only strict-prefix mismatch and direct0/representations1/cells1 remain historical facts. This source attempts the necessary downstream correspondence repair. It does not prove which old cached gate declined first or that Mixed now succeeds. Prior ten functional passes are applicable historical evidence only. Source29 has no Cargo, compiler or runtime qualification.

The narrow Source25-28 diagnostics are removed, but inherited Q1577 remains explicitly inventoried: eleven causal probe fields,429 reference lines and35 numeric marker lines in the permanent predecessor, plus the old opaque/QName activation. This review does not call them new Source29 defects or permanent resource observations. Their separately authorized provenance/removal, diagnostic-cost separation, strict/FMT and restoration gates remain due. HLD03/04/10/12/14, full working review, strict/scoped/LOCAL and all final riders are also pending.

Smells: 0. Nitpicks: 0. Return control with D1 open. No remediation or runtime was performed. END.
