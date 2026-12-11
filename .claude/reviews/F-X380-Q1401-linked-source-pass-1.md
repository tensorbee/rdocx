# F-X380, Q1401 linked controls, source pass 1

**Reviewed**: Frozen linked candidate and full affected coverage composition in `.claude/scratch/F-X380-Q1401-linked-candidate1-20261129`, against the canonical contract, Source12 runtime disposition and pinned production callees.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Identity and independence

All nine payloads authenticate against manifest `eb45fd7fb9a07c283aa0e561854ae7807be91007845a8b8d252b01900e336905`. Full candidate SHA-256 is `d8d389e1a1d4d12627e1312c43df8328be07c67577dabdf6d401cfcb18b23549`. HANDOVER is `fd0ccdbf443a8491c0b87b40edd33d4272b3edb10b93432649f2e9f28499ef72`. Every API pin authenticates, allowing later canonical-plan appends. Exact forward and inverse reconstruct from Source12 beforeimage `20b0acb2`. The complete phase8 prefix remains byte-exact.

A different agent authored the candidate. I reviewed earlier contract and constructor seams but did not author this change. Current progress and independent Source12 runtime review were read. No live product source, held tree or unrelated mechanism was used. No runtime or non-review write occurred.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

## Raw-copy linked coverage

The candidate accurately separates acquisition of a current input Source from registration of a later copied P destination. Generic copy_fragment_part performs real set_part even for equal-byte reuse at frozen field.rs.controls10:12630. This creates a different current Arc. The producer loop tests cache association with that actual current Arc at `:8624`, rather than with the earlier original input. A cached input therefore does not make every subsequent copied destination a hit.

Pass0 now requires completion1, hit0, batch0 and attempts/completions[0,0,0,1,0], with no scoped header publication. This matches the reached Source12 observation without pretending registration is a Source read. See `.claude/scratch/F-X380-Q1401-linked-candidate1-20261129/template.candidate.rs:8516`. Pass1 keeps the genuine copied/patched empty-S receipt and requires nonempty compose/repeat/finish work, registration1, read0 and no late scoped header publication at `:8527`. Pass2 still acquires the actual produced header2 through its alias, rejects original-lineage authority, then distinguishes the newly copied header3 producer from that cached input at `:8570`.

The original one-operation/evaluation lifetime, actual selected Source, later fresh programs, root publication, nonidentity style collision, own/imported reference graph, old header1/header2 users and save/reopen assertions remain. Only the three mistaken producer-frame expectations change. This preserves the mandatory edited empty-S producer followed by later SAME-operation factory, rather than replacing it with a cache-hit-only example. Pass1/pass2 expectations are source-derived and unexecuted, not observations borrowed from the stopped pass0.

## Separate actual-publisher cache-hit control

The new ordinary input is concrete and independent: selected prior-section header1, an old current header1 user, a complete comment0 range/reference, no header-owned relationships and an actual comments definition0. It is ordinarily packaged and reopened before invoking the unchanged genuine Some helper. See template.candidate.rs:8797 to `:8834`. No Source or cache entry is injected.

The absence of body comment references leaves phase-A comments empty. Selected-header discovery reaches the comment afterward, and the existing appended-comment allocator reserves1 after retained0. Frozen field.rs.controls10:7668 calls that existing extension. The actual comments implementation allocates through identifiers and appends only the selected new definition at `crates/rdocx/src/comments.rs:1251` and `:1297`. These predicates give the late original-key header edits a real changed value, distinct from early copied identity edits.

Before crediting a hit, the candidate requires exact initial header1 leaf reuse, final map0 to1, actual had_completed=false fresh header2 fork and one actual scoped header publication. See template.candidate.rs:8837 to `:8856`. The existing final-P path computes those edits from the retained original owner, allocates/repoints the fresh destination and invokes the real scalar publisher. That publisher validates the current frame and registers the produced current Arc at frozen document.rs.controls10:56941. The producer guard can then hit that registered Arc without replay. No equality search or direct test registration substitutes for this path.

The assertions require hit1, completion0, batch0 and no additional producer-phase Source calls, while preserving empty S. Earlier actual P publication work is not declared free or counted as S. See template.candidate.rs:8864. The saved and reopened graphs require exact old header1 bytes, imported-header2 then old-header1 target order, proper internal header relationships, all three fresh comment references1, definition IDs0/1 in order and their literal author/payload. See `:8874` to `:8930`. They do not identify an owner from matching text.

This source-backed input provides a genuine prospective current-producer-hit discriminator under the existing mechanism. Its hard reuse/map/fork/publisher assertions would reject a different earlier route before the hit counter supplies evidence.

## Coverage preservation and readiness

The independent own-relationship all-empty raw-copy control stays exact, including actual registration versus zero compose/repeat/finish/read and suffix work. The entire factory matrix and first-error function remain exact. Their separate Source12 four-context and Source11 three-error qualification remain bounded prior evidence, not new executions. Product Document/Field and phase8 behavior are unchanged. The new case follows still-unvisited linked/all-empty tails, so no later coverage is inferred if an earlier assertion stops.

The candidate closes Q1401's source-level oracle/composition gap without dropping the hit requirement or changing production policy. It is ready for Root's separate adoption/application/artifact/catalogue/body decision. It does not prove linked GREEN, producer completion, a current cache hit, scoped budgets or the new graph until actual execution reaches each assertion.

Installed SAME-INPUT Python LOCAL, original remaining controls, sensitivities/restoration, scoped checks, full independent working microscope, integration, provider readiness and final riders remain pending. Only this report is written. Review ends here.
