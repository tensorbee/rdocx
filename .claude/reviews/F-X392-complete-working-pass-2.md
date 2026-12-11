# F-X392 complete working microscope pass 2

**Reviewed:** Complete frozen nine-file worker diff against Base e605fd10ca30d7b2f9a578a522792dc515aabd73, 3726 insertions and79 deletions. **Verdict: 1 defect, 0 smells, 0 nitpicks.** The remaining defect is failed-prefix accounting under existing Q1578, not a new functional refusal failure.

## Independence and source authentication

This is a newly assigned independent reviewer. I authored none of the F392 implementation, tests, instrumentation, capture helpers or HLD changes. The earlier implementer returned this assignment before reviewing, so this report supplies the actual independent pass2. Only this review file is written. No compiler, formatter, product/helper execution, source/progress/HLD edit, process intervention, cleanup or commit occurred.

Read AGENTS, CLAUDE, WORKFLOW, generated/canonical microscope instructions, the governing canonical Fda plan, its five cited HLD areas, progress and previous complete/accounting source/execution reviews. Both shared tables record F392 in-progress. The worker remains work/f-x392-codex at the claimed Base/HEAD above.

Authenticated all25 Source3 packet payloads under `.claude/scratch/F-X392-Q1584-Q1586-source3-20261130/`, manifest326c321ad6aaaeb2f16f7c6eedd10c9e2a40a1b806b2e1ce1f915c758db29652. Actual comparison source is e750b9f090f2e2cdf7209c6efcfc6c6e8aa088329aaecc3edd6b69afff95475a and revision source138313f19b9953d85d88713216ac8e5380ed692d7a10aba7e1e6385f354317b1. All355 source and30 configuration pins match the frozen worker. Citations below refer to these actual Source3 files unless explicitly identified as canonical.

## D1, failed-prefix ownership and reader-buffer demand remain omitted

`.claude/plans/F-X392-design.md:613`

`crates/rdocx/src/comparison.rs:4435`

`crates/rdocx/src/comparison.rs:4471`

`crates/rdocx/src/revision.rs:4089`

`crates/rdocx/src/revision.rs:4270`

The adopted Q1578 contract requires actual owned work/storage observations to retain reached failure prefixes. Two concrete early-return paths still omit demand that already exists:

1. root_namespace_bindings owns the namespace attribute name at comparison.rs4435 before its fallible value decode4436 through4442. binding_owned_bytes and binding_owned_capacity are updated only after the successful push at4462, through4471 onward. For the existing work carrier's badNamespace root at67318 onward, FootnotePart first reaches this opening reader and returns its old decode error before the generic tree parse. The allocated name `xmlns:w` is therefore omitted entirely from the owned-byte/capacity observation. The test checks copied XML, parse prefix and old error, but does not require the reached namespace-name allocation. This is the same failed-prefix ownership invariant already repaired inside the different generic element_scope path by Q1580.
2. XmlTree reads an event into its real buffer at revision.rs4049. A successful Start or Empty read can then fail inside element_scope or push_element at4089/4099 or4106/4116. Those question marks return before the normal buffer-capacity sampler4270. The other sampler4079 covers only a failed read_event, not these post-read failures. A direct first-root namespace decode failure therefore records zero tree_buffer_capacity despite the successful opening read's nonempty buffer. A later oversized bad opening can similarly lose its new capacity and retain only an earlier smaller sample. Existing nested decode partners establish namespace-string work but do not assert this failed-event buffer demand.

Observe the actual name ownership before the fallible decode, preserving successful value accounting without double counting. Observe the actual reader buffer after the read and before any subsequent fallible event processing. Add direct discriminating error-prefix assertions for both owners, retaining their exact existing errors and inactive-window behavior. No new quota, parser pass, public observer, allocation policy or product error is needed. These are source-derived counterexamples, not newly executed failures. Both belong to the remaining Q1578 accounting defect and must close before completion.

## Full behavior and preservation assessment

The late guard at comparison.rs1793 follows the projected no-op and all original postconditions, immediately before sole publication. It borrows the prepared inputs and actual operation new_ids, exits at the required empty/absent/common-empty prefixes, and classifies common signed omitted/explicit-normal owners independently of counts or payload equality. The complete candidate collector Result precedes the intersection refusal. Existing old errors remain authoritative.

The Some-only ancestry at comparison.rs5126 onward uses the same parsed tree and admitted vector, qualified Word move kind and genuine new-ID membership. It walks above the nearest paragraph without changing the old site fields. Same-tree indices come from existing parsed parent links. No changed XML writer, namespace admission, schema placement, relationship, identity, custody marker, resolver or Source authority was found. Python and CLI retain the Native semantic owner and staged publication boundary.

Independently compared all37 original collector operands with the explicit None migrations outside the additive F392 carrier:13 production and24 test calls. All old Python and CLI bytes remain exact prefixes. The four Python literal ZIP wires independently match their declared hashes through static literal extraction, without importing tests or product code. Native fixed graphs, mandatory new-after, repeated references, carried7/new8, nested ancestry, old-error injection/reset, actual no-op, held models and public destinations provide substantive discriminators. Python retains real paragraph/run/note/revision handles, and CLI distinguishes absent output from existing sentinel bytes. These are synthetic controlled fixtures, not new Word provenance.

The Source3 eighteen let chains preserve condition order and borrow scope. Its local concrete MoveCase alias introduces no public abstraction, and the three unit expect_err changes preserve messages and assertions. The new observation scope restores phases on success/error using the existing sole holder. Legacy six-value and Native eight-row protocols remain separate. Logical BTreeMap entries, usable hash capacity, actual Vec/String reservations, cumulative copies and component peaks are not represented as exact heap bytes or simultaneous RSS. Reused admission is separated from new parser work. The two omitted failure prefixes above prevent complete accounting closure.

## Evidence, HLD and remaining gates

Consumed the existing independently assessed exact OLD/Native10 and96-cell, installed40, CLI106 and seven compiled omission/restoration epochs at their recorded scopes, and inspected the current deciding inputs/assertions. The completed Source2 six-body accounting epoch has its own source/artifact/guards and actual execution assessment. Its strict22-diagnostic failure remains preserved. Source3 mechanical cleanup and any new strict results have separate epochs. This review neither reruns those checks nor relabels their source identities or grants full LOCAL.

All five HLD edits stay within the approved impact list. They describe physical common-owner/new-move ancestry, late atomic refusal, unchanged custody, the shared exact error and compatibility narrowing, meaningful sensitivities and truthful work units. HLD14 retains F406 and original acceptance debt. The HLD12 failed-prefix promise is precisely why D1 remains a defect.

Correctness, panic, OOXML preservation, consumer composition and structure checks found no additional defect. Smells:0. Nitpicks:0. Final successful-domain Word/schema, original45A/14G, RC3, independent Q28, source/lifetime/RSS, immutable49/seven samples, compatibility/WASM/package/full sprint gates, intentional behavior commit and prepare/integration remain explicitly due. A refused call has no new pending output to resolve. Known gap-marker registration debt remains separately tracked and is not a new finding here.

Review END. Return to orchestration for remediation and another independent pass.
