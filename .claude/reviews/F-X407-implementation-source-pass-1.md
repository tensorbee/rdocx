# F-X407, implementation source, pass 1

**Reviewed**: Frozen implementation source1, MF27 `0beec0c2301379a7ab71c19e8d0dd393770a095525ba276a945b087e8023900c`, handover `960ad542ac7c116ce9f1cde397062bebc1d42e21380a63fd8f0ed656b8e046f3`. The full working diff has seven files, 2946 insertions and 402 deletions. This successor changes three existing Rust carriers against the test-first/Q1646 predecessor. Governing Root plan388ecb includes Q1660. I authored neither the F407 shipping implementation nor its original test bank or Q1660 changes.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in this pre-runtime applied source assessment. This is not compilation, fixed GREEN, full working/scoped acceptance or LOCAL completion.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Authentication and contract

Authenticated all27 sealed packet members, all7463 current tracked-input pins, source355 and configuration30 against the actual F407 worker. The actual branch is work/f-x407-codex at4d6d9eba. BACKLOG and CURRENT_SPRINT retain in-progress. Actual comments43d8316f, document32d1805b, template39a186eb and progressc2f97dd6 match the packet. Root canonical plan388ecb and coupled F381399ff6 are the governing contracts, not the historical worker ffa82 plan. No pending F381 implementation was treated as an available provider.

Read the canonical microscope command and the cited current comment/template ownership intent in HLD03,04,10,12 and F407 HLD14. The five promised HLD updates remain explicitly pending. The implementation does not claim that design approval or this source pass satisfies them.

## Transaction and physical ownership

`crates/rdocx/src/document.rs:33728` first calls the existing prepare_and_reopen_staged and only passes its returned candidate into the new proof. `crates/rdocx/src/template.rs:3282` and `crates/rdocx/src/template.rs:6309` are the two actual finalization callers. Their evaluation drop and commit remain after success. The ordinary no-change return remains before finalization at3274. Earlier callback, version, parser, allocation, writer and staged-reopen Results retain their owning order. No global save/commit validator or intermediate copied-definition gate was inserted.

`crates/rdocx/src/comments.rs:5137` stages and flushes a private original view after the old candidate Result. The proof reads it and the prepared candidate without editing either graph. Main ownership is considered before actual glossary owners at5172. Physical target identity deduplication at5443 and owner-scoped marker inventories retain independent before/final counts. The main/glossary equal-numeric-ID discriminator remains at document62551 and following. Shared marked sources and shared physical definition/companion targets refuse through comments5242 and5378. The existing actual main relationship roster, not a guessed filename or rId, supplies main sources at document50264.

Defined marker decreases select original seeds in physical definition order at comments5222. One original/final edge census builds adjacency at5250, then a forward pending stack selects the required connected ancestry/retained-descendant component at5269. Each selected graph uses Some while before/final marker counts remain external. At5329 the final graph must contain every retained marked definition, preserve retained parentage, reject duplicates/unmatched ranges and keep every retained root nonorphan. Root0 cannot borrow root3 or a glossary root's anchor. The exact orphan refusal is at5352. This path performs no GC, parent redirect, padding anchor, source grant or candidate replacement.

## Shared reader and physical identities

The common graph at comments4693 keeps selected=None in the existing five production roles. It retains the old marker-first, definition, typed parse, companion and cycle order. Existing parsed and companion override operands stay in their old positions. The two F407 proof calls at5312 and5315 are the new production Some consumers. The caller census includes production and cfg(test) callers, with the definition reader forwarding the same selection.

Some(empty) is an empty graph request at4700, distinct from None. Other Some requests suppress only the internal marker inventory at4713. The definition reader at4512 projects raw selected definitions only after physical row qualification. The actual declaring root/prolog and exact selected raw entries feed the existing CT_Comments parser through4380. This preserves inherited namespace and producer context without a second typed grammar.

The physical identity census at4239 runs before selected logical rows are accepted. Selected paragraph keys are compared against all physical definition claims at4802, including nonterminal paragraph owners and case-equivalent unselected claims. Companion physical key counts precede unrelated logical skipping at4880. Selected durable claims are compared with all physical commentsIds claims at4904. Known selected nonterminal companion misuse refuses at4957, selected parent ownership remains checked at4994, and selected cycles use the existing ancestry test at5051. Distinct unrelated missing/unknown logical linkage is skipped only after that identity boundary. Malformed selected IDs/keys and unprovable selected linkage are not admitted as foreign rows. None has no selected identity prepass and therefore retains its old fallible domain/order.

The new existing-carrier test at comments8766 discriminates None versus Some versus empty, independent physical inventory, unrelated-parent isolation, selected terminal/nonterminal alias collisions, known selected nonterminal companion misuse, durable collisions and a distinct unrelated row. These are source assertions awaiting actual execution, not observed passes.

## Q1660 independent changed-contract assessment

The adopted Q1660 section at Root F407 design295 applies the already approved finalizer invariant to the exact existing destructive F378 T/S consumers. This is a consistent contract change, not permission to weaken unrelated General/rich/healthy conditional coverage. Both original fixture constructors and the General, rich, note and reuse helper bodies remain byteexact in the frozen preservation comparison.

`crates/rdocx/src/document.rs:64410` retains the actual public legacy/versioned/formatter inputs. It now observes the real import prefix, selected0/1 and literal maps2/3 then4/5 before asserting the exact final root0 refusal. The actual formatter callback location/occurrence checks remain. At64545 the receiver and held clone are checked against the original package, and the actual original Header and live/reopened ownership are checked. It does not serialize or expose an uncommitted candidate to replace former success assertions.

The actual Source/Bytes helper remains substantive and asserts its imported.source branch before its finalizer in template's existing helper. At document64275, both existing scoped callers retain selected owner/maps, one actual selected Header and the reached Some parent where applicable, then require the exact refusal. The original note suffix at64347 keeps actual changed Header Source publication receipts and original note custody, while fresh staged note IDs must remain unpublished. The earlier-note public consumer at64104 retains actual producer-bound source-frame, owner, edit and published-frame receipts at64205 through64237, then verifies unchanged original note/bookmark output. These are prefix observations from reached real operations, not fabricated candidate access or successful publication credit.

`f407_assert_unchanged` at document62208 checks original model, identifier, comments and extended owner Arc identity, package parts and exact receiver/held serialized bytes. Q1660 invokes it on the refused receiver. The historical F378 delivery remains history. Changed-source scoped consumer acceptance still needs execution. No successful copied output from a refused operation is claimed.

## Observability and preservation

`TemplateCommentWork` at document10065 uses the existing StagingWork owner, not a second TLS. The explicit const initializer at10268 includes all25 private fields. The checked merge at10099 covers all24 numeric fields and preserves invalid on overflow. The old six-value public read/reset protocol at10472 remains separate from the private test read/reset at10231. Real upper staging Arc clone sites are observed at30152 and following. Marker/entry scans at comments3680 and3810 publish consumed prefixes and completed records after their fallible closures, so reached failed work survives. Definition projection, identity and closure storage observations use explicit units. Shared uncompressed package payload lengths are retained-view extents, not unique heap, compressed archive size or RSS. No resource quota or Source read credit is added.

The new work control at document62854 separates no-change and old-error zero-proof cases from unaffected, affected-success and refused attempts, checks the private reset and old six-slot type, repeats identical inputs and distinguishes unrelated payload extent from actual scan work. The partial-marker control at62821 distinguishes full marker removal from an invalid final unmatched pair. Neither has run on this fixed source.

Independently compared the complete original F407 TEST-FIRST block before/after: byteexact, including28 prospective cases and literal graphs/maps/callback operands. Python8 and the four Q1646 selection/registry/policy files are unchanged by this implementation successor. Q1646's earlier independent source pass remains applicable. Full working Python selection still requires actual mandated collection and installed bodies. No skip or fixture-generator substitution appears.

## Actual evidence and remaining gates

Authenticated all98 members of actual OLD MF85486025, handoverd2611c71. It actually attempted28 cases, with18 completed predicates and10 expected-refusal frontiers. Its destructive public/native and helper successes are OLD counterevidence. The unprinted Results in three scope cases are not assigned invented values. The old library and11 exported input packages remain historical and exact. That evidence does not establish any fixed implementation runtime.

No Cargo, compiler, probe, formatter, runtime, source edit or progress/shared-state write occurred in this review. Only this review file was written. Fixed compilation, all original and additive Native bodies, original F378 changed consumers, composed F381 common-reader controls, installed Python8, meaningful compiled sensitivities, strict affected lint, five HLD files, full working/scoped/LOCAL and final integrated Word/schema/Source/resource/hash/CI/SemVer gates remain pending. Return to the integrator for implementation orchestration.

END
