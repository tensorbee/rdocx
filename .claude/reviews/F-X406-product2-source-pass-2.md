# F-X406, Product2 affected source, pass 2

**Reviewed**: Independent affected source preflight for Q1390. Two immutable Rust diffs, 63 added and 5 removed lines, against the authenticated Product1 checkpoint. Different production author. No live worker, runtime or private donor input was inspected. This is not a full working microscope or FIXED/LOCAL qualification.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. Q1390's missing pair-candidate accounting is addressed at the actual predicate site, with independent zero/one/many and shared-inventory assertions. Actual measurement and fixed outcomes remain pending runtime assessment.

## Authentication and applicability

HANDOVER hashes to `6c16ce0c36b96a921d6e6a08b0bfd7e5bbd24e62131f07446ea29ae13ee1a808`. Independently authenticated all32 `members` by size and SHA-256 under manifest `d7c66fdf2b9fb22a0f7a3e641b69fcb5a4478ddd2a8f52b1aacbf4342857496c`.

Frozen afterimages are comparison `895abf40db7d5a43f6093a883b77174171f83a6f27c43bb855ef6e3091f9da00` and revision `c2d1006b9732d9e91622e056c0cdc6d96c33617c329569c2b35d435c2f9feb32`. Each candidate is byte-identical to its afterimage. Both beforeimages exactly equal Product1's preserved afterimages. Independently replayed both forward and inverse patches in memory and recovered the complete declared images.

The7196 tracked,355 crate and24 Native map rows change only these two source entries versus Product1. Both image hashes and lengths agree with the source-map records. All30 configuration rows remain exact. APPLY records before/after source hashes and actual pre-mutation guard authentication at `.claude/scratch/F-X406-product2-20261129/APPLY.json:2`. END records the frozen released source boundary at `.claude/scratch/F-X406-product2-20261129/END.json:2`. This review authenticates those frozen records and payloads, not the current worker tree.

The canonical plan independently hashes to acknowledged `4ed936b51c0788064161ae5a99a4ec73f54b66cbaf78b0e20f0fb0e8586ec856`. Its Q1390 ruling is at `.claude/plans/F-X406-design.md:354`. The actual source acknowledgment is retained at `.claude/scratch/F-X406-product2-20261129/worker-progress.freeze.md:79`.

Product1's source review independently hashes to `230b00073dab1653086091fd1345b3bc2eaed21f25f48e24921f6f421caa84c5`. Its single D1 concerns omitted repeated cached-pair predicate visits, with no other production finding. That unchanged production assessment remains applicable to unchanged bytes. It is not a full test-design, HLD, working-microscope or runtime approval.

All comparison/revision source citations below refer to `.claude/scratch/F-X406-product2-20261129/comparison.rs.after` and `revision.rs.after` respectively.

## Counter semantics and iterator state

The new field lives in the existing cfg(test) observer at revision:313. Existing default initialization sets it to zero, and begin/take preserve the existing no-active-observer rule and consume/reset behavior at revision:353 and:365. The change adds no release field, public API, quota or credit.

The increment is inside the actual `pairs.iter().filter` closure at revision:2547, before its unchanged boolean comparison. Every evaluated candidate is counted, whether matching or not, including evaluations made by the second `matching.next()` uniqueness check. It is not derived from pair-vector length, owner count, extractor-call count or a predetermined expected value.

The iterator remains lazy. A reference failing the earlier actual element/run/wrapper/paragraph checks never evaluates the predicate. No match scans the reached roster and returns None. One unique match is found by the first next, then the second next examines all remaining candidates to exclude another match. Multiple matches retain their original early second-match refusal and count only predicates actually reached. No extra iterator traversal is introduced to make a metric appear complete. The proof boolean, error propagation and early-return semantics are unchanged.

The caller's actual per-part immutable tree and optional cached inventory remain unchanged at comparison:5839. The old ordinary helper runs first. Only its None plus the existing completely selected closed-note premises calls the new route. `get_or_insert_with` builds the real qualifier inventory once per part, including a cached empty result. Repeated references to distinct eligible owners can therefore scan the same cached roster independently, which is precisely the missing Q1390 term.

## Getter and caller compatibility

The existing cfg(test) getter now returns Option<[usize,4]> at revision:365. The original indexes0/1/2 still contain qualifier calls, precheck and side visits in the same order. Index3 appends the actual predicate count. The numeric-only extraction diagnostic includes that same field. It discloses no donor metadata or payload.

Independently checked all getter uses in the frozen source. The cleanup call at comparison:62325 ignores the result. The four measured reads at comparison:64256, :64317, :64373 and:64392 use indexed fields, with no array destructuring, exact three-element assignment or cross-crate consumer to invalidate. Existing observer initialization and ParagraphMove construction do not gain a required new production initializer. CALLERS.json agrees with this census.

## Independent zero/one/many expectations

The work body independently parses physical input before enabling measurement at comparison:64226. It counts qualified moveFromRangeStart and moveToRangeStart elements and checks each against the literal fixture pair count. It separately inventories actual admitted reference sites and distinct owner IDs, requiring one reference per distinct eligible closed owner. The expected predicate count is physical source pairs times that independently checked owner count. Neither the production classifier nor returned observed counter supplies the expectation.

The existing controls are one pair with two distinct owners, one pair with four owners and two pairs with four owners. Each valid reference has one unique actual matching pair. The iterator's first next plus uniqueness next therefore visits the full cached roster for each reference, yielding2/4/8 total predicate evaluations. Comparison:64262 retains the independent assertion of exactly one actual inventory build, and:64274 checks the new visits. The old owner-count, provider element/side visit, complete metadata occurrence and copied-string assertions remain. Setup work occurs before the measured observer begins, so its census is not counted as extractor search work.

The four old ordinary directional cells still require no pair inventory, now also no predicate visits at comparison:64318. The true zero-reference control derives and removes the actual allocator reference, proves both physical reference inventories empty and requires zero predicate visits at comparison:64373. Empty input similarly requires zero inventory and predicate visits at comparison:64392. These distinguish no attempted pair search from actual repeated cached work. They do not assert that all parsing or all work is zero.

No extra malformed duplicate-pair test is needed to justify this passive site change. The current provider supplies qualified complete pairs, and this counter preserves the actual early termination of any reached extractor input. The present positive controls bind the relevant valid cached uniqueness behavior without changing production policy.

## Preservation and pending gates

Only the existing f406_pair_note_old_green_and_work body changes in comparison. Every comparison byte before and after that body remains exact against Product1, including all independent destination, count, selection, held, error, special and publication tests. The entire revision suffix after the extractor, including all revision tests, remains exact. The revision diff changes only the existing observer field/getter and the predicate's cfg(test) increment. No new file/module/trait/generic, second policy helper, synthetic Source, authority rule, parser, renderer guard or resource allowance is introduced.

The source packet still calls for one fresh identified default-feature artifact and all six exact catalogue/body pairs, with every positive catalogue completed and validated before its body. No existing OLD observation becomes fixed GREEN because instrumentation was added. The static expected counts are not actual runtime measurements.

Root separately reported a completed fresh LIB and an execution-private output-directory-only config adaptation during this review. Those are outside this frozen source preflight and were not independently consumed or credited here. Their exact artifact/config/source guards and actual body results belong to the later runtime assessment. No evidence gap is inferred solely from that separately disclosed adaptation, and this report supplies no runtime success claim.

## Defects

0 found. Q1390 is addressed at source level. No new Q1391 finding is manufactured.

## Smells

0 found.

## Nitpicks

0 found.

## Not found and limits

No missing actual predicate increment, fabricated count, iterator-policy change, getter compatibility break, reset-state regression, lost independent graph assertion or new Source/quota authority was found in the affected diff. This is a clean affected preflight, not a clean full implementation microscope.

Actual fixed six-body semantics/work, all donor destination and legal publication lifecycles, meaningful sensitivities with exact restoration, scoped checks, current five-file HLD impact, independent full working microscope, integrated genuine LOCAL and installed/native/schema/resource/compatibility/final riders remain due. Root's canonical HLD work is context, not verified completion here. No Cargo, policy, Native, Word, Docker, GitHub, target or live/held worker-tree action occurred. Only this report was written. END.
