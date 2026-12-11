# F-X357, original witness contract, pass 1

**Reviewed:** The bounded private original-witness mechanism and its necessary earlier table-owned hunks, three source files, 409 added and 37 removed lines in the complete patches. Current styles SHA-256 is 3172ff1883aa285a2b034ad32aa48517a9064183c5dfb35883df6df1ae287551. This is an independent mechanism and resource audit, not the full F357 contract or microscope gate.

**Verdict:** 2 defects, 1 smell, 0 nitpicks. Return the bounded mechanism for remediation.

## Identity and authenticated inputs

Reviewer is the actual Codex agent `/root/contract_362_fresh`, a nonauthor of F357. Prior F362 reviews do not constitute authorship of this mechanism. I consumed earlier qualified table, defaults and border evidence within its recorded provider boundaries, without claiming a fresh audit of every historical provider.

The review used canonical head 955098b8422287321a7f7850a197194cfde40dfb and the frozen INPUTS file `/private/tmp/s961-f357-witness-review-input1/INPUTS.json`, SHA-256 def93bec965a76feaff6c6cc7bb6d32a38fad16514652c13ebef92d9c17b9d13. All 10248 pinned path hashes were independently authenticated before and after inspection. The readiness recipe, preflight audit and three-member manifest, product1 and its 31 members, and product2 and its 82 members were consumed with their actual manifest schemas. Historical failed packets remain historical evidence.

The actual source is `/private/tmp/s961-f357-current-tests1/tree`. References below identify this private source, not an integrated implementation. The sole canonical design remains draft, including its chronological bounded directions at `.claude/plans/F-X357-design.md:764` and cost scrutiny at `.claude/plans/F-X357-design.md:777`.

## Defects

### D1, Start tcW assignments do not invalidate the previous scalar witness

`/private/tmp/s961-f357-current-tests1/tree/crates/rdocx-oxml/src/styles.rs:1018`

The final selector derives semantic assignment eligibility from `style_table_assignment_slot`, whose tcW case accepts only Empty at `/private/tmp/s961-f357-current-tests1/tree/crates/rdocx-oxml/src/table.rs:282`. Both the value decoder and the parent-slot update consequently ignore a Start tcW, at `styles.rs:1049` and `styles.rs:1105` in that same source directory. Ordinary CT_TcPr parsing does assign width from a Start tcW. Its successful Start branch explicitly retires an earlier observed Empty at `table.rs:2183`, and the actual assignment is at `table.rs:2220`. Sharing the observation helper therefore does not share the complete ordinary assignment policy.

A source-derived discriminator uses a retained recognized conditional tcPr containing an earlier Word Empty tcW with width 240 and a later foreign Start r:tcW with width 480. Both have a redundant local xmlns:w, while r inherits the original relationships binding. A root-only lower Some publication that changes r to Word makes the later Start the actual ordinary width assignment. The selector ignores that event and keeps the earlier 240 certificate live, permitting deletion in the now unselected earlier child. The conditional producer calls the actual CT_TcPr reader at `styles.rs:4471`, retains its observations, and returns unchanged raw bytes when the complete original projection matches at `styles.rs:4525`.

This is a static counterexample, not an executed test or a claim of current Native reachability. Existing late-frame fixtures require both competing children to be Empty at `styles.rs:7908`, so their passing results do not cover this event variant. Track successful semantic supersession independently of eligibility to mint or retarget an omission certificate. An unqualified Start winner must retire the earlier certificate without acquiring child authority. Add the actual retained-producer regression and compatible None, unchanged binding and local-rebinding controls.

### D2, outer docDefaults competition leaves superseded defaults certified

`/private/tmp/s961-f357-current-tests1/tree/crates/rdocx-oxml/src/styles.rs:1009`

The final scan recognizes direct docDefaults under styles at `styles.rs:1000`, but its group slots omit the styles/docDefaults assignment. Group LAST selection and invalidation run only for a mapped slot at `styles.rs:1124`. Ordinary CT_Styles parsing instead replaces doc_defaults on every successful qualified direct wrapper, for Start at `styles.rs:3825` and Empty at `styles.rs:3854`.

A concrete public-model discriminator starts with genuine modeled bold defaults and appends a later opaque r:docDefaults to CT_Styles.extra_xml. Give that later wrapper local xmlns:w but no local r binding, and put a valid Word rPrDefault/rPr/b with false value inside it. Full publication emits the modeled defaults first and the exact extra bytes afterward at `styles.rs:3924` and `styles.rs:3930`. In the conservative snapshot r is relationships, so the extra is foreign. A root-only lower Some that binds r to Word makes the later wrapper the actual selected defaults. The earlier modeled defaults and their descendants are now unselected, yet no outer group slot invalidates their certificates. Their redundant declarations can still be omitted, violating the requirement to keep unselected bytes exact.

This is a static lower-API counterexample, not a runtime or Native claim. It requires no promotion of the opaque later wrapper and no general changed-layer schema. The necessary behavior is conservative retirement of the already certified earlier defaults subtree when a later ordinary defaults assignment wins. Add an actual original-producer regression with unequal, equal, unchanged and local-rebinding cases. General new-layer eligibility remains separately pending.

## Smells

### S1, every opaque nesting level carries all dense owner slots

`/private/tmp/s961-f357-current-tests1/tree/crates/rdocx-oxml/src/styles.rs:992`

StylesFinalFrame embeds twelve scalar slots and eight group slots regardless of which element it represents. The event loop constructs and pushes the full arrays for every Start or Empty, including elements with local=None and root=None, at `styles.rs:1036` and `styles.rs:1062`. Product2 records the actual target size as 5496 bytes per frame in `/private/tmp/s961-f357-original-witness-product2/HANDOVER.md:23`.

Thus unrelated deep opaque content grows dense witness storage by at least 5496 bytes per simultaneously open element, even when the number of certified owners and needed semantic slots stays constant. It also initializes all twenty slots on scalar leaves and unrelated events. The reservation is fallible, but the amplification is inherent in the representation rather than a missing benchmark. Disclosing the frame size does not remove that avoidable coupling between opaque depth and all-family ownership storage.

Keep the namespace and geometry depth frame compact, and materialize concrete owner-slot state only for elements that can own it. Preserve the adopted dual-frame semantic checks and pending error seam. No RSS, timing, out-of-memory threshold or total-linear claim is made here. Full finite-phase and allocation-failure acceptance remains a separate obligation.

## Evidence and checks without additional findings

I traced original immutable XML ownership, finite role production, selected scalar decoding, complete closed-bold model and emission tagging, original versus final coordinates, root-only prefix and tail checks, exact physical-parent ordering, retained table observations, conservative Source/direct-fragment paths and context unwind. I found no additional defect in those bounded paths beyond D1 and D2. No valid same-start producer counterexample was established. The physical sort is explicitly O(RlogR), and exact original parent identity is checked rather than reconstructed by nearest containment.

The new closed-bold domain is limited by the complete live CT_RPr predicate and the producer tag. Passing equal bold alone does not certify arbitrary RPr, PPr or raw-bearing layers. Two namespace maps, owned URI/key strings, undo/depth/header/deletion storage and simultaneous lifetimes remain actual costs. Existing library decoder allocation is not relabelled as prepaid work. I found no additional unsupported new trait, generic, module, public signature or model clone in the bounded increment.

The successful packet is bound to styles3172ff18, tableeb1a8d91 and pPr9e170a42, with the earlier qualified run-properties and borders sources unchanged. The actual product2 artifact is fresh:false, SHA-256 3d8711b9a769e44637d51e1f92128d5d032edf4d2e92ea443fe13a46806f29bc, with 34 retained dependency outputs. I inspected assertion paths, row outcomes and child receipts rather than treating the supervisor exit as semantic proof. All 27 listed children actually waited 0 without timeout. Seven groups report 4, 10, 23, 4, 16, 7 and 12 passing rows. Old30 and eight controls pass. The 23 table rows include observational and old-policy rows, not 23 new qualified owners.

The prior two conditional failures now pass unchanged expectations, and the former three original plus eight retained-base rows reach the stated membership and independent byte assertions. Product1 compile101 remains setup failure, not semantic RED. Product2's exact four-token correction does not relax predicates or expectations. Unavailable short-lived cwd observations remain unavailable. These retained executions were not replayed in this review. D1 and D2 require their own subsequent executed regressions.

## Nitpicks

0 nitpicks.

## Limits and handback

No full B1-B4, all165-family, allocator/error-priority, finite-phase/backend, current Native admission/API bridge, 15-mutant, strict gate, LOCAL, baseline49, Word, bindings, performance or final sprint acceptance is granted. Newly added metadata errors must still remain pending until old mandatory writer, root, read, proof and append failures have had priority. No complete failure-injection proof was supplied for this increment. Those disclosed pending gates are not manufactured findings.

Lower Some(r=Word) evidence is distinct from canonical Native r-shadow refusal. No current Native execution or noncanonical q-supplier acceptance is inferred from the older private prototype. Source eligibility, work funding, quotas and full resource acceptance remain hard pending.

Only this review file was written. No source, runtime, target, helper, scratch, Git state, status, plan or evidence was changed. The pass ends with this report. All review ownership returns to INT for separate remediation and any next bounded direction. This report grants no Source continuation or story approval.
