# F-X387, Q2114 parent repair contract, pass 1

**Reviewed**: Proposed Source100 same-scan boundary records, qualified child-data transport and actual-derived parent display projection, against the actual Source99 marker and current strict guard implementation. The separate A7 material proposal is excluded. Independent contract audit only, with no source, plan, scratch, compiler, runtime or target changes.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. The proposed preorder projection/check sequence cannot satisfy the required deep unchanged ancestor case. Source100 must not proceed under this version of the contract.

## Defects

### D1, recursive parent equality runs before intermediate ancestor projections exist

`.claude/plans/F-X387-design.md:11286`
`.claude/plans/F-X387-design.md:11293`
`.claude/scratch/F-X387-Q2114-actual-parent-repair-20261202/HANDOVER.md:247`
`.claude/scratch/F-X387-Q2114-actual-parent-repair-20261202/HANDOVER.md:303`
`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:19295`
`../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:12791`

The proposed stage changes only the currently visited parent's display, executes its original full equality, commits and discards its stage, then descends to child tree checks. Actual GuardField::PartialEq recursively compares result_fields before comparing the current parent's display. Thus that equality also reads the intermediate ancestors' independently flattened displays, even though their tree visits and proposed projections have not happened yet.

Take the explicitly required deep unchanged ancestor case with root R, unchanged cached-result parent P and converted child C, using genuine parsed Simple input and Complex current representations. The qualified leaf mapper normalizes C. Both R and P retain their separately produced flattened displays. Staging R removes the proved C end token and inserts its actual data in R's display, but does not normalize P's separate GuardField display. R's full equality first compares its result_fields, reaches P and rejects P's still-unprojected display. The traversal returns the parent error before reaching P's tree visit. This remains a failure even if every record, physical association, inventory and R coordinate map is otherwise correct.

The actual marker establishes only the one-parent case, where the direct TIME child guard is already equal. It does not establish that this ordering composes through another unchanged ancestor. The contract expressly promises deep unchanged ancestors at HANDOVER line 303. Its one-parent rollback stage and unchanged preorder check cannot deliver that promise as written.

Recommendation: specify a concrete bounded traversal/staging mechanism in a revised contract that makes every affected descendant and ancestor representation projection visible before the unchanged root parent Eq reads those guards recursively. Retain original source/budget/error traversal priority, actual-value atomic rollback for every touched guard on refusal, unchanged full Eq and its intended call count, and truthful storage/move/lifetime accounting. Do not solve this by ignoring child equality, copying wanted parents, cloning guard/model payloads, moving old source errors earlier, or retaining unmetered buffers at every depth. The revision must explain the ownership and undo plan, including a genuine two-ancestor positive and a changed outer-parent refusal that restores all touched values. Merely moving child recursion ahead of the parent check without reconciling old error priority is not sufficient.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Checks with no additional findings

### Actual cause and strict semantic boundary

The sealed 7,774-byte marker exactly matches the sole F387_Q2114_PARENT_EQ line in actual Source99 BODY-01.stderr. Following actual GuardField Eq, both parents agree on QUOTE instruction, form/cache/flags/legacy, child TIME guard, graphs and selected readonly source. Both displays are Some, and their sole deciding difference is the direct Simple data Boundary versus the Complex child's extra generated end. Wanted unavailable provenance/properties/slots and current populated observations remain real availability differences, rather than a reason to fabricate wanted facts. The proposal correctly preserves those channels and excludes physical bookkeeping from the causal claim.

### Same-scan physical and domain records

The proposed private record uses the already selected typed owner route, actual active entry domain, child part range and parent source stamp. Actual qualify_display has both the typed child key and SourceSnapshots occurrence associations at the nested begin seat. Its existing field stack identifies the matching close. This supports a same-scan optional record without a new parser, Source or text-based lookup. A real empty result still has entry/exit and physical ownership. Missing or incomplete optional proof remains unavailable without altering the old display or capture eligibility.

The contract requires same part Arc/hash, role/story/owner context and actual marker projection within the child's whole physical extent. Pointer equality is only a conjunct. These requirements are stronger than an equal text/ordinal guess. Field-part projection remains the existing current-source mechanism. No source/hash/inventory replay is authorized to create a record.

### Coordinates and unavailable facts

Both existing producer-side coordinate changes are identified: Control insertion in qualify_control_sites and a leading data prepend when a converted field contains nested results. The new records must be updated at their actual insertion cuts before they are consumed. Commit preserves the distinction between display positions and readonly fact-index values. It also updates provenance, control and empty-property atom indices, nested start/end/cursors and populated readonly vector positions. No source/slot/scalar ranges or fact values change.

The proposal requires exact synthetic token ownership and refuses removal when a real source/provenance/property/control or populated readonly fact refers to that end. Its old-atom and old-cut map, sentinel dimension and insertion/removal preflight provide a concrete coordinate plan. Truly unavailable mappings stay empty. The actual current data/domain supplies the new Boundary, and no wanted atom is copied.

### Leaf transport and caller closure

The optional final output on the existing private leaf mapper can carry the produced inventory's already-owned data without rerunning the inventory. Old inventory/error and metadata-record Results remain first. Empty proved absence is distinct from unavailable output. The role-level sparse witness-index vector becomes usable only after the original unique-count check. Host/related calls reborrow or borrow the same actual transport, while existing direct unit callers select None.

The actual textual census identifies seven leaf-map invocations plus declaration and three nested-map invocations plus declaration. The added GuardField member requires initialization, reset and Clone accounting and remains outside semantic Eq. Existing owners/frame-size observations need their actual updated sizeof. No lower/public signature, provider, API client or new product file is required by this proposed private comparison scope.

### Moves, work and refusal controls

For one parent's display, draining actual atoms into one projected Vec while retaining original capacity, removed synthetic atoms, insertion positions and coordinate map is a substantive reversible move operation. It does not require cloning opaque/typed parent payloads. Preflighting allocations and dimensions before installation can leave old values intact on unavailable projection. The selected work rules require actual visits, moves, exposed capacities, new data/domain copies, failed prefixes and lifetime/drop observations through existing units, with sticky measurement invalidity rather than a new semantic error.

The directed controls appropriately require genuine leaf mapper qualification, real domain/physical ownership, empty and controlled results, disjoint siblings, unavailable/stale/ambiguous proof refusal, changed real parent semantics, nonvacuous available coordinates, overflow and rollback. They preserve the untouched complete original selector and require later no-diagnostic qualification. These controls do not cure D1 without the revised traversal mechanism. The diagnostic removal must remain a separately preserved semantic image and reviewed epoch.

## Authentication and limits

All five proposal manifest members authenticate, manifest SHA-256 `aab1af66fd64fd7ad75b314a488846d9fd422294eb8d33e11b8e09ae29c8040b`. HANDOVER is 20,923 bytes, `9b5fd7d2c1f0f56798fa04863b003ee5d7b6bb6ba43b9bc08830616832552b14`. Its execution/source/progress/inverse evidence pins authenticate. The older 1,274,119-byte canonical pin remains an exact prefix of the current appended plan.

Current sole plan is 1,310,185 bytes, `2deaa06bdedb146c3f08507db73c011312736db8a79e1ac8937974d17765fdc1`. Only the Source100 parent-repair portion was assessed. The separate A7 amendment receives no verdict here. Source99 comparison remains `511ceec5ac102c459f4054e168b77c53d2813688c9ce5d68d3f5229feb5fac94` and the repair is unapplied.

No new parse, Eq, compiler or runtime was executed to produce this review. The actual marker is preserved causal evidence, not a repaired result. INT must disposition D1 and obtain a different review of the revised contract before granting the product source lease. Existing lower applicability, current Native requalification, HLD intent, diagnostic removal, full client, resource, SemVer/F-X321 and final acceptance obligations remain pending. END.
