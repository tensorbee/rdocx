# F-X353 restart consumer readiness, pass 1

**Reviewed**: Bounded next tests-only E2/E3 recommendation in the six-member restart consumer-readiness packet. Manifest SHA28319cc81148281b1bb58b8b785700c776e01c92bb01506a801562ae895b4ba4. This is an independent static readiness assessment, not implementation, compiler, fixture or runtime acceptance.

**Reviewer**: /root/restart_f373. I authored no F353 storage, observations, source, tests, plan or this recipe. My separate F348 work remains frozen and was not resumed during this review.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in the bounded next E2/E3 tests-only recommendation. No full F353/provider, production getter, transaction or publication-barrier approval follows.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Reader and writer premises

The proposed E2 uses the actual legacy reader and a later duplicate-body parser failure, not a fabricated old Result. It first requires a Ready baseline, then the same actual read with a real needed-reserve fault and proof that registration occurred before the error. The explicit premise-gap branch prevents an early admission failure from being reported as priority success. The recipe also preserves private partial facts rather than inventing complete rollback. See `.claude/scratch/S96.1-restart-20261116-1/F353-consumer-readiness-restart1/RECIPE.md:54` and `:56`.

The source supports this characterization. source_document applies same-operation and old sticky checks, builds the actual reader inputs, then propagates the real document parser Result before committing publication or installing returned read_facts. A failed reader therefore supplies no successful returned model permission. See `.claude/scratch/S96.1-restart-20261116-1/prototypes/F353/tree/crates/rdocx-oxml/src/document.rs:7641`. Initial registration evaluates the existing current work first, stores the new snapshot/facts and only afterward calls the old register Result. Existing partial insertion is real, so observing it after a later failure is compatible with the proposed test. See `.claude/scratch/S96.1-restart-20261116-1/prototypes/F353/tree/crates/rdocx-oxml/src/text.rs:3172` and `:3249`.

The E3 setup names the existing actual checked-checkbox reader, setter and prepare path. The proposed tests must retain successful returned Field/source pairing and qualify the sufficient-buffer positive before interpreting zero/short-slice transfer failures. write_run_field is crate-visible and accepts an existing std::io::Write implementer, so Writer over a mutable slice needs no fake error producer or new trait. Its real preflight/split stages remain before actual emission. See `.claude/scratch/S96.1-restart-20261116-1/prototypes/F353/tree/crates/rdocx-oxml/src/document.rs:33337`, `.claude/scratch/S96.1-restart-20261116-1/prototypes/F353/tree/crates/rdocx-oxml/src/document.rs:6763` and `.claude/scratch/S96.1-restart-20261116-1/prototypes/F353/tree/crates/rdocx-oxml/src/text.rs:23637`.

Ready/Pending schedules must compare the actual error variant/kind, prefix and real counters at each reached stage. A setup/preflight failure does not qualify an intended transfer-error row. The recipe explicitly requires these premises and does not promise zero output or refunded work. Existing reserve_inner_xml advances emitted before a later write may fail, and the retained failed-write control preserves spent work. See `.claude/scratch/S96.1-restart-20261116-1/F353-consumer-readiness-restart1/RECIPE.md:62`, `.claude/scratch/S96.1-restart-20261116-1/prototypes/F353/tree/crates/rdocx-oxml/src/text.rs:6613` and `:35173`.

## Private bridge and observation purity

Private visibility is correctly identified rather than bypassed. OriginalFieldFacts, its context enum and numeric fault Cell are private to text.rs. FieldOriginRegistry itself is crate-visible. A separately authorized cfg(test) bridge in that owner can control the existing numeric fault and inspect actual stored categories for document tests without exposing facts or inventing a production getter. The proposed observer borrows the caller's registry, so it need not reacquire that mutex. The recipe expressly requires disabled/reset behavior, no facts mutation, no unrelated Source upgrade and honest observer allocation cost. See `.claude/scratch/S96.1-restart-20261116-1/prototypes/F353/tree/crates/rdocx-oxml/src/text.rs:2835`, `:2858`, `:2930` and `.claude/scratch/S96.1-restart-20261116-1/F353-consumer-readiness-restart1/RECIPE.md:64`.

This is a viable tests-only scope recommendation, not an assessment of bridge code that does not exist. Exact implementation must preserve the old24 diagnostics, numeric fault sites, original Results, disabled gates and actual effects. E2's failed read may leave retained private facts without a returned live Field, so a diagnostic registry observation must remain distinct from a usable current join. No new Source, ledger, allowance, permission or event completion may be inferred from that observation. The recipe and test matrix preserve these distinctions.

## Dependencies and deliberately open work

The recipe does not presume the absent F362 joint read-identity API. It uses the existing source_document path and leaves F362 incomplete. It treats the private tri-state getter and parse_simple_field probe as future separately assessed design. The real parser exists, but mapped=None does not register an Original Field. See `.claude/scratch/S96.1-restart-20261116-1/prototypes/F353/tree/crates/rdocx-oxml/src/text.rs:12190` and `.claude/scratch/S96.1-restart-20261116-1/F353-consumer-readiness-restart1/RECIPE.md:74`.

The production contradiction remains explicit: checking required context before a fallible writer cannot establish that the otherwise-later old writer error wins, while running that writer speculatively can copy and charge before context. No real selected preflight/prepared-copy boundary resolving that order is supplied. E2/E3 characterization cannot close it. No generic Result wrapper, early sticky latch, free writer, refund, late finish_source check or retroactive grant is endorsed. See `.claude/scratch/S96.1-restart-20261116-1/F353-consumer-readiness-restart1/RECIPE.md:70` and `:72`.

Full image and exclusive owner partition, actual materialization and checked debit/completion, Native adoption, public/internal callable selection, typed required-context error policy, F362 completion and every full-story/formal/final obligation remain open. The sole plan remains draft. No A1-A10 or LOCAL gate is satisfied by this assessment.

## Authentication, exclusions and return

Read HANDOVER first, then the complete recipe, consumer inventory, test matrix, pins, sole canonical plan/progress, original retained-context source27 HANDOVER, prior independent storage assessment and applicable repository review guidance. Traced the actual snapshot/fault storage, registration/current joins, reader/publication, preparation, writer and reserve boundaries. No correctness, contract, private-visibility, dependency, error-order or observation-purity finding beyond the recipe's own explicit open boundaries was identified in this scope. No OOXML/schema behavior changes are proposed by this tests-only recommendation.

Independently authenticated all27 packet/pin members,8655362 bytes, plus all5067 restored tracked Source files,138016414 bytes, before and after review. SHA, size, mode and actual restored mtime all match, with0mismatches both times. Current textdaa083f014873dc055c29cb45bb105b870d241bb36f93ae7167b9d786322def9 and document844f5f2ff82ddc15a3ef98e3255fe6d886dd53cbaff499d7398d28a91284587b are unchanged.

No source import, Cargo, compiler, target, process probe, runtime replay, source/expectation correction, status or commit occurred. All24 storage diagnostics and proposed E2/E3 tests remain uncompiled/unexecuted. Their pending rows are not successful priority evidence. Only this designated review report is written. Review ends here and ownership returns to Root.
