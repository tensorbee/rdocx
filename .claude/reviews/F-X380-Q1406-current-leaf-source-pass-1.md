# F-X380, current-leaf producer fixture, source pass 1

**Reviewed**: Frozen Q1406 candidate, one pass2 assertion block in existing template.rs, plus the affected selected-input, producer, suffix-fork and retained-owner invariants.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. The corrected producer predicates are source-backed, but a later unvisited Arc assertion contradicts that same raw-copy route.

## Authentication and independence

All11 payloads authenticate against `.claude/scratch/F-X380-Q1406-current-leaf-candidate1-20261129/MANIFEST.json`, SHA-256 `4979461da707ae48bea2c3f61f125cb4f3b42f1565fa8d0cc32b43f2b382aec2`. HANDOVER authenticates as `482ad1001d70939587d937480b24914e3a8feb58d784ec915fa3cfe4f6fcdc4f`. Full candidate is `8505e0b1ec9f306acf163d89d3d16ddf332fb80c8fc0e0ac8ed6f809e82d9361`, from full beforeimage5cbb5c52. Forward and inverse independently reconstruct both entire images. All API pins authenticate, allowing append-only canonical-plan updates.

The7188 proposed tracked entries retain exact membership and change only the template hash. Documentbda90018, field2b0e3b87 and all other paths are unchanged by that projection. These are candidate maps, not an actual application receipt. The OPC package implementation inspected below also matches the frozen CURRENT-TRACKED hash.

I did not author this fixture, diagnosis or candidate. This affected review consumes the canonical contract and independent Q1403 path runtime pass5. It does not rerun or upgrade that historical frontier. No held tree, private donor, DATA output, Cargo/native/Word execution, source edit or scratch/tracker change occurred. Only this review file is written.

## Defects

### D1, the post-copy old-owner Arc assertion contradicts the admitted raw replacement

`.claude/scratch/F-X380-Q1406-current-leaf-candidate1-20261129/template.candidate.rs:8652`

After pass2's nonidentity S graph checks, the fixture still requires the current old header1-merge-1 Arc to be pointer-identical to copied_frame retained from pass1 at `:8579`. That is incompatible with the exact route this candidate now requires. Pass2 reuses the same physical old-owner path, but copy_fragment_part writes bytes.to_vec through set_part at `.claude/scratch/F-X380-product1-20261129/field.rs.controls10:12662`. The OPC method at `crates/oxml-opc/src/package.rs:1197` replaces that entry with the supplied new Arc. Thus the current old path has a distinct allocation even though its bytes remain identical to the held pass1 frame.

The producer then registers that actual new current Arc. The subsequent S fork reserves and writes a different fresh nested path at field.rs.controls10:11368 and `:11377`, then publishes that fresh destination. It does not restore the pass1 allocation at the reused old path. The candidate itself correctly derives this raw-copy Arc replacement to explain completion1/hit0/registration-only work, so requiring the opposite allocation outcome later is internally inconsistent.

This assertion has not executed in the prior run, which stopped earlier at producer_batches. It will reject the supported copy route if preceding graph checks pass. Preserve the genuine pre-import pointer/cache and original-lineage checks at template.candidate.rs:8420. In the separate normal remediation phase, make the post-copy assertion observe the actual replacement Arc and its legitimate current Source association, while independently retaining exact old-owner bytes, old held-frame bytes and relationship/old-user graph. Do not change product copy behavior, claim equal bytes prove Source origin, inject a cache entry or simply drop old-user coverage.

## Smells

None found.

## Nitpicks

None found.

## Source-backed producer correction

The selected input really changes to first1/count1 at template.candidate.rs:8461. Its selected second paragraph has no main bookmark definition. The existing renamed_names census at frozen field.rs.controls10:6944 therefore contributes no selected body name. The equivalent-leaf predicate at `:10281` excludes references only when they intersect those renamed names. It does not disqualify this no-own-relationships leaf merely for defining its own bookmark.

For the actual alias source wire, deterministic equal-part selection chooses the current lower-case stored path. Existing import logic at field.rs.controls10:7000 then treats it as reused, so early fresh-story identity allocation is absent. Raw copy still changes its Arc. With no late P owner edits, desired equals current and the final-P publisher skips at `:8359`. Its transport has an empty retained recipe, a genuine current-input Source from the actual factory and a newly copied current Arc. The producer loop at `:8627` cannot hit the old Arc cache and correctly completes only registration after frame validation.

The candidate's batch0, exact attempts[0,0,0,1,0], registration input size, exact initial alias-to-stored reuse and empty late-owner-update predicates at template.candidate.rs:8596 are therefore justified independently of the failing output. Attempt/completion equality remains checked. Registration is not a Source-aware read.

Nonidentity HeaderOnly then requires the existing suffix fork, where allocate_copied_story performs the next own-name allocation. Prior pass1 already allocated the selected body and own names1/2, while this pass2 P selection allocates neither. The retained MailMerge3 and HeaderOnlyMerge1 graph expectations remain source-backed, with fresh_owners1 correctly added at `:8612`. Their actual execution remains pending.

## Preserved coverage and limits

Pass1's real edited P receipt followed by empty S is unchanged. The later same-operation current-source factory, lexical alias, pre-call Arc/cache and original-lineage negative remain exact. The downstream names, references, style graph, old users, final save/reopen, independent all-empty case and real publisher-cache-hit case are unchanged. The factory/error functions and disjoint DATA driver also remain exact. D1 is an affected invariant exposed by this candidate's now-explicit raw replacement, not a proposal to weaken those obligations.

Fix D1 in a separate candidate and obtain affected independent preflight before another application/run. No new body, completed downstream graph, genuine cache hit, LOCAL, installed identity acceptance or final qualification is earned by this review. Preserve every prior raw epoch and unvisited stage. Review ends here.
