# F-X378 whole owned working microscope, pass 1

**Verdict**: 1 defect, 0 smells, 0 nitpicks. Do not prepare or complete from this pass.

Independent implementation review against the current canonical product source. No implementation, fixture, expectation, HLD, status, Cargo, target, UI or controller change occurred. Only this review file was written. Live worker document.rs/field.rs were not used while the separate campaign owned temporary variants.

## Identity and scope

Read `.claude/scratch/F-X378-working-source3-review-20261129/HANDOVER.md` first, then the approved sole contract, source inputs, complete owned product diff, prospective owned HLD and limits, worker progress, relevant earlier findings and canonical microscope rules. The approved contract is SHA `14074887a3c852ac4d6cf40eb9fa3eb40543aa744fae24c73e3df6d61dc091fe`, including Q118/Q120 publication/map requirements, the original-occurrence/carrier correction, retained partial-field compatibility and the adopted actual production Bytes continuation.

Authenticated all360 members under manifest `c7bf6b07f62bf134ce5b9adac5ccf8e1fed73c419c64de7a2a04696a5209fea5`. SNAPSHOT contains the exact355 frozen Source3 inputs. Independently regenerated the6508-line,284572-byte owned diff against actual canonical product bytes. Exactly five files differ, with no unrelated provider product delta:

| Frozen affected input | SHA-256 |
|---|---|
| crates/rdocx/src/comments.rs |2964e89d59de0642d25223ea7e176ec5baef3ef9a9ae8e8d92fc7dcbe87d0c9e|
| crates/rdocx/src/document.rs |5cb8bb77655dcdfcf0e55eaeabacdc1a9757316bc7b17d50238cdfedf6ddbb9d|
| crates/rdocx/src/field.rs |d948e791b7bfddf274297a922ce9ee468345a3a2f995cc0f6acbc359a222e1ee|
| crates/rdocx/src/template.rs |8b5f105d4a4a8ed815089d9ecaed8b305705411d719f3cbc8b5ab9c1e10956fa|
| crates/rdocx-py/tests/test_core.py |2a5fbea9cd14db21b024f23973bd40a7b503ba06ec9eecb1b771bcad3c664973|

All worker citations below mean `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x378-codex` at these frozen snapshot identities, not an in-flight mutant. The snapshot was bound against canonical Root75c83cbcc3121d87c6117825ac8d1f145504cf86. Whole old worker HLD/provider documents are not treated as current canonical documents.

## Defects

### D1, GeneralRef instruction events are absent from the new reference handoff's logical value and physical spans

The new `fragment_reference_occurrences` records decoded Text at worker `crates/rdocx/src/field.rs:8490` and CDATA at `:8503`, then sends every other unhandled event to the wildcard at `:8522`. There is no GeneralRef arm. The pinned quick-xml reader emits general/character references as separate GeneralRef events, not Text payload. Decoding and unescaping the adjacent Text does not recover that missing event. Consequently neither the completed logical instruction nor its carrier span inventory includes it.

A concrete source discriminator is a completed qualified complex field whose instruction is `REF Late&#x5f;Name`, with actual newly selected owner bookmark `Late_Name` and a nonidentity appended map for that name. The census instead concatenates `REF LateName`. The target check at worker `field.rs:8608-8614` then misses the actual appended key and returns no required handoff edit. The original entity-bearing reference still denotes the old name while the newly imported definition has its allocated different name. A plain-text spelling of the same instruction takes a different path, violating the accepted original-target/current-carrier and actual final owned-reference contract. The main and earlier-note consumers of this new handoff are at worker `field.rs:7826` and `:7918`.

A second consequence uses an entity outside a recognized target: when a rewrite does occur, `field.rs:8635-8656` replaces only recorded Text/CDATA spans and leaves the unrecorded entity bytes behind. The reconstructed full instruction omits the entity logically while its old physical event can remain at a different effective position. This is not harmless preservation of the original instruction or a complete simultaneous edit.

This is a static implementation finding, not an executed new public RED or a claim that every package reaches this representation unchanged. The existing ordinary identity collector also handles Text/CDATA without GeneralRef at worker `field.rs:19554-19578`. That related old omission must not be mistaken for evidence that the new logical census is complete. The newly appended-owner handoff still has the explicit accepted requirement to preserve the actual original instruction meaning and physical carriers. A repair needs bounded current admission/representation qualification, preserving historical results rather than calling this already tested.

Recommended normal remediation: include the actual qualified entity event's decoded scalar and complete physical span in the same current carrier, using existing entity/error policy. Keep owner/path/stack correspondence, actual completed-A prediction, original-key precedence, unmatched tails and no-new-name early exit. Do not turn an unsupported or unrelated entity into a new eager refusal. Add a source-bound discriminator for numeric-reference target spelling and a retained entity beside an affected target, alongside plain Text, split carriers and CDATA. Qualify a genuine main or old-note input through its actual preparation before claiming semantic RED/GREEN. Preserve exact raw bytes for unaffected/unmatched references. Coordinate the shared ordinary collector only through an explicitly bounded disposition, without an unrelated parser rewrite. No remediation was performed here.

## Whole-contract and implementation assessment

- **Correctness and contract**: D1 above remains blocking. Otherwise the reviewed dataflow retains actual original part/definition handles before pruning, preserves completed A maps and allocates B deltas without cascading source-key maps over generated output. The selected roster retains physical StoryId/part/range/namespace/source context. Note maps are kind-scoped, comments retain actual source owner and allocator/paragraph results, and new dependency selection uses original definitions. Existing full111 and owner-local relationship/opaque/external policies remain substantive, with Native body-only and F380/F381 policy separate.
- **Publication and ownership**: Freshly owned stories may be finalized, while reused old parts receive a fresh copy and only operation-imported parent relationships are repointed when a final map changes meaning. Old-note updates use the actual current full part and checked root-framing coordinate transport. Real scoped compose/repeat/finish/publication calls remain on the reached source path. Outer candidate/reopen/commit and refusal state snapshots remain intact. The explicitly unproved genuine public absent-program-source origin is not inferred from the private Bytes input or a namespace/byte comparison.
- **First errors and work**: Old fallible preparation/import/program checks precede the appended phase and Bytes handoff. Empty delta definition selection and absent appended reference names have explicit early returns at worker `field.rs:10011` and `:8542`. Conditional final publications retain actual A results when no B update is required. The Bytes method snapshots only actual comments name/Arc at worker `document.rs:56356` and couples changed comments after its old checks at `:56533-56572`. No-comments, unchanged part/Arc and Source-selection branches do not call the new comments writer/read handoff. A changed A comments publication is real work even with no B delta. source_model_comments, repeat/finish, parity and existing checked reader installation remain actual calls, not authority from equality. No new quota, credit, source role or reset was found. These source facts do not discharge the still named actual no-new-work/source-work and resource qualification gates.
- **Panics and bounds**: No separate new panic/bounds finding was established. Existing expects in the new phase are preceded by selected-owner/model/part correspondence or validated selection. Source edits check framing, order/nonoverlap and current source equality. Ordinary allocation and parser errors remain Results. This is not a claim of exhaustive runtime safety or final resource proof.
- **OOXML and preservation**: D1 is the equivalent-event representation gap. The inspected nonidentity note/comment/relationship maps otherwise keep namespace-qualified atoms and original owner-local targets. Raw opaque/foreign atoms are checked against their original physical bytes apart from explicit namespace closure. Section and excluded-owner selection remain distinct. Final schema/Word acceptance is pending and was not inferred from XML parseability.
- **Structure**: No separate smell or unauthorized public API, module, trait, generic, flag or dependency was found. The private original/selected/map/reference records have actual importer and delta/correspondence consumers. Existing helper factoring serves both old and appended work. The only template addition is a cfg(test) substantive caller using the existing production method and real evaluation, not a replacement product implementation.

## Acceptance and evidence coverage

All21 Source3 Native result members authenticate under manifest `c2df85543ce11aeac4f91b4b2e42e39c17ccca1510dbe42003753dbeff345910`. Actual artifact metadata selects the exact worker manifest, rdocx lib test profile and default/html-import/render/system-fonts features. Both catalogues select their exact one test. The aggregate's actual footer and `LOCAL32 visited=32 failed=0` agree. The independent root-module comments body has its actual passing footer. Strict lint2 END0 and its independently reviewed five lint changes remain separate evidence, not functional proof from lint.

| Contract | Assessed evidence and limit |
|---|---|
| A378-1/2 | G/N/X graph, full111, host/source collision, parent/definition, foreign/opaque, repeated/transitive, normal/special inventory and own rId target assertions are substantive. D1 adds a missing equivalent complex-instruction representation discriminator |
| A378-3 | Separate, sections and regions check actual output multiplicity, owned copies, save/reopen and unchanged original inputs. Existing shared companion exclusion remains |
| A378-4 | Public legacy0/1/2, grammar1/formatter and actual Some/Bytes callee/parent continuation are exercised. Formatter uses original locations with occurrence order. S-SOME checks genuine changed B Source/fullpart publication. S-NONE reaches the actual production Bytes hook, not a test-only surrounding repair. Public absence origin and full source/resource work remain explicitly unproved where recorded |
| A378-5/6 | Reuse/fresh-copy and old-user bytes, actual malformed/missing/opaque/external/signature/late allocation Results and held package/model/identifier state remain exact predicates. Separate old-only versus combined first-error cases compare full Results |
| A378-7 | Actual returned style/abstract/numbering maps, suffix/cascade and shared-definition/reference assertions cover newly selected note/comment dependencies, while header-only dependency work remains F380 |
| A378-8 | Python test is authored over8 parameter cells with actual public signatures, literal expected graphs, unchanged source, held destination staleness, bool-index refusal and empty no-op. It checks installed extension suffix/hash when executed. It has not run installed and its exact constructed package bytes lack the pending same-package Native qualification. Neither AST validity nor Native fixture similarity closes this final acceptance |
| A378-9 | Current32/comments functional and strict/static evidence are real. Nine-axis meaningful sensitivity, actual restored GOOD, remaining source-work/first-error controls, full independent clean microscope and integration/provider ancestry are not supplied by this pass |

The strict uncoupled-comments negative at worker `document.rs:117178-117215` uses a fresh ordinary-published clone and the existing unpaired operation state, asserts the exact lost-source refusal and package/relationship/comments/dirty invariants, then leaves the original positive writer/readback path independent. It does not clear a map or force Source absence. This is useful functional evidence, not a complete resource or publication-work census.

The305-line prospective owned HLD diff preserves F378's intended mechanism and consumer limits, with stale provider/history differences expressly disclosed. It must be reconciled against actual canonical HLD before integration. No broad rejected adoption was retried or treated as authority. D1 and all required subsequent source/evidence changes need affected HLD/check/review reconciliation through the normal separate remediation phase.

## Categories and remaining gates

- Defects:1, D1.
- Smells:0.
- Nitpicks:0.

The controller preflight `38b98933` is static and gives no meaningful kills or restoration credit. This microscope consumed no campaign runtime and does not predict its outcome. Keep actual campaign results, no-new-B/current-comments/source-work controls, scoped/static checks and clean successor microscope/integration pending until separately earned. Installed Python/exact package correspondence, typing, SDK/schema, Word, Source/resource/F286, immutable hash49, CI/SemVer/full verify and sprint review remain final debt. No provider completion, prepare, commit or final acceptance follows this pass. END.
