# F-X398, microscope, pass 3

**Reviewed**: the complete seven-file working diff of worker `rdocx-s961-f-x398-codex`, branch `work/f-x398-codex`, HEAD and Base `b83aab4b3b83277147d55fbf47c0a7b3e4cd7f2b`, 8829 additions and 511 deletions across all six canonical microscope aspects, plus the exact lint-qualified candidate composition `737ae8b9aa0b7e31837afdb2b730aca671bf0651e5fb20b70630cd014b8662e2`.

**Verdict**: 0 defects, 0 smells, 1 nitpick. Pass 1 D1 remains closed by the recorded Q1028 disposition and its actual OLD/FIXED runtime. This is a fresh independent implementation review, not feature verification, scoped completion or final acceptance.

## Identity, independence and inputs

Reviewer is the OpenCode worker with model dgx/GLM-5.3-Flash-EXL3, implementing host opencode, session GLM A, logical slot A alongside GLM B. I did not author F-X398 product source, tests, the lint candidate, the recipes or any evidence packet. GLM B authored the lint and recipe packets under owner opencode. I wrote only this canonical review file. No source, plan, progress, run state, scratch, Cargo, rustfmt, git mutation, target, saved executable, process, network or cleanup action occurred. The ended prior GLM A session and the retired Codex gate role were not resumed. No subagent ran.

I read `AGENTS.md`, `CLAUDE.md`, `.claude/WORKFLOW.md`, the canonical microscope command and the latest canonical plan `.claude/plans/F-X398-design.md` including every ruling through Q1040. The dispatch HEAD `a5253882` is an ancestor of current canonical HEAD `a2608a49`, and the plan file at the dispatch HEAD hashes to the same `2c9251c3f9b394b39b8f4b402e6dc8579d0e640f7b2713ea742af85f0ab9d206` as the working copy, so no ruling was missed. Canonical `CURRENT_SPRINT.md:138` records F-X398 in-progress. The worker-local stale plan was not substituted.

Authenticated inputs, all byte-exact against their manifests.

- `F-X398-full-working-source2-20261125`, manifest `262920369c63c2573991bb6036a194432e4d1c20d6d0dcfcdac3294adbf4c553`, all 40 ordinary members exact. Current comparison image `ad511cc06c606c855b1e3791ecc29a9c5a2e903315e88de7cc182cf389db5866` at 1861356 bytes. Full diff independently confirms seven files, 8829 added and 511 removed lines.
- Live `SOURCE-PINS` source13, all 13 files exact right now, including comparison.rs at `ad511cc06`. The config5 identity is the four pinned Cargo and toolchain files plus the packet CONFIG.json, covered by the same verification.
- `F-X398-lint-successor-proposal1-20261125`, manifest `5722b0bf8e0f24334879f63f82548150df0de9fae61988149bd682502ff769ec`, all 16 members exact. `before-comparison.rs` is `ad511cc06`, `fixed-comparison.rs` and `fixed-prerustfmt.rs` are both `737ae8b9aa0b7e31837afdb2b730aca671bf0651e5fb20b70630cd014b8662e2`. Its SOURCE-PINS is byte-identical to snapshot2's, and the other 12 pinned files are live-exact today, so the whole effective candidate is exactly candidate comparison.rs plus unchanged source12.
- `F-X398-lint-qualification-successor1-20261126`, manifest `f9e19c8b5bb7e1b3865620093da323b8953d506972760b290773739bb10a8b86`, all 24 ordinary members exact. RESULT.json hashes to `7e45078f46fc088dd22f0eaf7acad97d84ac43b72780a16d2d229d960aecc971`. Compared against the original packet manifest `8a1877f3f5d490864bc10b81cbd285aa86080d3dd3aa72d9a9b48e0dac4be371`, exactly one member is new (`CORRECTION-PROVENANCE.md`), exactly one differs (`HANDOVER.md`), and the other 22 copied receipts are byte-identical and re-verified on disk.
- `F-X398-seven-mutant-recipes2-20261125`, manifest `6c660c0453e42b6c868165a1673fe8fb0832e295777bff530390cdc300f53f94`. Its `good-comparison.rs` is byte-identical to candidate `737ae8b9`. The packet contains no runtime receipt, log or result file, so the seven recipes remain unapplied, uncompiled, unrun, zero kills.
- Prose custody `.claude/scratch/F-X398-recipes-pass1-prose-custody-20261126`: the retained original report hashes to `b32033c30fddbe1969b967450f4466e40b52f4977327f485c8d746e7ac085c2f` at 9372 bytes and the canonical corrected report `.claude/reviews/F-X398-seven-mutant-recipes-glm-pass-1.md` hashes to `5f3a3b33986f9749a30f00d813982825266eed76e63ef007d10e65e2a6049c1e`, also measured at 9372 bytes by me.

## Consumed ended audits and canonical errata, with applicability

I consumed, without repeating their bounded work and without substituting them for my own audit.

- Ended GLM A lint pass 1 `e9e25ff0` and pass 2 `ebc3861e97ae395f9d45852ada915e1b393f82bde79c025380b1ecc542e5c243`. Applicable to the exact images `ad511cc06` and `737ae8b9` and the runtime packet receipts only. I independently read FORWARD.diff in the successor packet and confirm the five edits are the Q1029 private type alias, the Q1030 equivalent short-circuit collapse with preserved order and error text, and the three Q1031 struct-update initializers whose explicit `input_role: 0` equals the Default usize value. Behavior preservation is evident from the diff itself and was additionally established by the recorded A/B/C run with exits 0, 0, 0.
- Ended GLM A seven-recipe review `5f3a3b33`, as corrected by Q1038 and Q1039. Applicable as a prospective recipes audit over good image `737ae8b9`. Q1035 makes RECIPES.json authoritative for the cosmetic M01 and M04 description wording with identical semantics. Q1036 retains the conservative three-string M07 kill bound, so unlisted errors earn no kill credit. No campaign ran, so zero kill credit exists either way.
- Canonical errata verified against packet facts by me. Q1037, the unchanged copied-member count is 22, matching my own comparison of the successor against the original manifest. Q1039, original and corrected recipe reports are each 9372 bytes, matching my own byte counts, and the receipt's after value of 9374 stays superseded inside the immutable original receipt.
- Historical Codex pass 2 `d53c5955` is superseded for this gate. Its role-change checkpoint records that it is not the required verdict. I did not use it as evidence for any conclusion below.
- Q1028 source review `66450ce0` and runtime packet `7427d311` remain the recorded four-context OLD/FIXED sensitivity evidence. I inspected the current implementation of that repair directly rather than trusting the aggregate pass count.

## Full implementation audit by aspect

The F398-authored product surface is `crates/rdocx/src/comparison.rs`, `crates/rdocx/src/revision.rs` and the two HLD files. The `document.rs`, `paragraph_properties.rs` and `run_properties.rs` deltas are exactly the F397 donor images `b128429f`, `4e645b83` and `76a719e2`, whose provenance file records whole-image equality to integrated `707843d7` and to canonical HEAD `0aca7adc`. I verified all three live pins. This remains an approved forward composition with no fresh F397 provider completion claimed, and consumer compatibility is assessed below inside the F398 paths that call into those files.

### Correctness

No finding. The Q958 analyzer at `crates/rdocx/src/comparison.rs:3602` builds its scope stack only from the supplied parent plus real local declarations, resolves prefixed names against actual bindings, treats an unprefixed element through the actual default including explicit absence, exempts unprefixed attributes, interprets only the recognized MC prefix-list, QName-list and xsi:type vocabulary, and refuses unresolved nonempty prefixes and duplicate lexical or expanded attributes. The closure helper at `:3797` closes only external dependencies, preserves local shadows, and verifies equal meanings plus unchanged non-opening bytes.

The run-group ledger at `:19591` binds each logical group to all of its physical members once, refuses zero-count or unproved shared coverage, handles split complex Fields through their real detached or replacement source, joins same-owner continuations into one group, and refuses leftover unmatched members. Capture at `:19687` requires one live source occurrence, excludes synthetic Field-result ownership by result origins, unproved owners and role-7 paths, ties source and staged descriptor cardinality to the parsed hyperlinks vector, and verifies the checked source closure growth before subtracting it from physical ranges. Finish at `:19802` requires exact receipt cardinality, ordered nonoverlapping nonempty outputs, exact staged input equality per entry and unchanged copied shell spellings.

The restorer at `:20221` re-derives the final child start from the published paragraph, requires the exact tracked-child tail before any replacement, rebases receipts by the measured start, and replaces envelopes in reverse order so earlier fixed offsets stay valid. Per envelope it validates the four known attributes and opaque attributes against the real source and current scopes, closes only child dependencies that the shell change would reinterpret, keeps current revision children verbatim, verifies the restored root meaning, and finally closes paragraph-level external obligations with the equal-inheritance comparison. The Q1028 transport at `:21186` requires the whole post-property tail identical and all leaf ranges inside it before applying the checked displacement, with body cardinality at `:21234` and a unique control interval at `:21262`. The control final prefix at `:22195` derives from actual post-finalization `content[..slot]` lengths including whitespace slots.

The Q988 and Q991 dispositions are implemented as adopted. `deleted_paragraph` defers early deletion exactly when a stage is selected at `:19443`, `final_paragraph` at `:15299` defers only for kind del with a stage and absent move ID, and moved and None callers keep passing `None`, confirmed in the diff for `moved_paragraph` and `compare_paragraph`. The no-result dispatch at `:11693` skips raw lookup only for kinds the existing callee treats as result-free, preserving enumerate ordinals, per the adopted Q991 scope and its recorded runtime.

### Contract

No finding. Body eligibility at `:12580` selects only carried unpaired paragraphs with no move, filtered by `ordinary_whole_owner` at `:20209`. Cell eligibility at `:21397` and control eligibility at `:21990` apply the same filter to their carried unpaired paragraph owners. Synthetic result frames, moved prefixes and paired or matched owners never gain the stage. The three finalization hooks sit at the adopted placements, body `:12999` before interleave at `:13012`, cell `:21562` before rendered assembly, control `:22180` before slot-prefix translation, and each refuses a nonzero leaf count for a selected slot at `:20396`. The private signatures match the approved contracts, the five-operand restorer plus stage at `:20221`, capture and finish at `:19687` and `:19802`, and the optional receipt operand on `tracked_paragraph_children` at `crates/rdocx/src/revision.rs:1231`. No post-tracking call to the modeled span correlator exists in the restorer. The plan-named control bodies `preserves_authored_scope` and `refusals_are_atomic` were never approved as such, and their substance is carried by actual approved assertions cited under Tests.

### Panics

No finding. The only direct indexing and subtraction sites in new product code are bounded by construction or by preceding checks. The scope stack unwrap at `:3666` is invariant-safe because End refuses underflow before pop. The moved-prefix suffix measurement at `:12915` follows an `ends_with` refusal. The wrapper-relative subtractions at `:19576`, `:20291` and `:20295` operate on positions inside the wrapper opening. The child-relative replace at `:20351` operates inside the measured fragment. The receipt arithmetic uses checked addition at `:20312` through `:20317`, and logical and physical extents use checked adds at `:19658` through `:19664`. Slot table writes at `:22178` use monotone marks. Test-only unwrap and panic use remains inside the tests module.

### OOXML

No finding. Prefix-tolerant read and fixed-prefix write behavior is untouched. Unmodelled bytes survive, opaque gaps and non-frame children are pushed verbatim by the tracked publisher, restoration copies the source shell opening and closing byte-exactly and keeps current children verbatim except for verified meaning-preserving closure, with non-opening byte equality enforced at `:20080` and `:3826`. Expanded names, not prefix spellings, drive every known-attribute comparison and meaning comparison, and authored redundant declarations survive in the shell and in the primitive test at `:27967`. Empty-default absence is made explicit rather than invented, local shadows keep precedence, and reserved-binding validation refuses `xmlns` and wrong `xml` spellings at `:3683`. Paragraph property order stays first-child enforced at `:20284`. Child order of revision wrappers and marks is unchanged publisher behavior.

### Tests

No finding. The changed assertions discriminate rather than aggregate. The live and reopened cohort body at `:43363` requires real Begin and End events, Whole balance, carried-field validation, exact Q935 literals, empty extra attributes on the parsed hyperlink, immediate model, package-entry, content-type and relationship custody, and finally both cohorts Ok. The lifecycle body at `:43536` runs gain and loss, both cohorts, both policies, compares content types by real value semantics at `:43542` and `:43726` per Q979, requires exact link counts, single Field markers, real relationship identity, independent policy baselines and an empty second comparison, with eight completed rows asserted at `:43766`. The terminal alias body at `:30360` retains the authored q, z, x, MC, XSI and foreign-w shell literals in pending output at `:30475` through `:30484`, edits a real direct cached-result run inside the hyperlink membership, and verifies both destinations through reopen and repeat comparison. The helper-domain body at `:27923` covers prefix tokens, QName tokens, shadows, absence, duplicates and refusals, and the receipt body at `:27977` refuses swapped receipts and confirms no partial publication. The revision test at `crates/rdocx/src/revision.rs:4929` proves equal roots stay distinct physical receipts, nested Field roots are excluded, observation does not change publication, and a later callback error publishes nothing.

### Structure

No finding. New constructs are concrete private structs and enums with distinct data consumed in the same files, one private type alias in the candidate, and one optional crate-private operand threaded through existing private publishers. There is no new trait, generic parameter, public API, visibility widening, crate, module, file, feature flag or forwarding wrapper. The donor composition adds no F398-authored code in the three donor files.

## Composition with candidate 737ae8b9

Live working source remains `ad511cc06` and is frozen during this review. The prospective candidate `737ae8b9` differs from live by exactly the five behavior-preserving lint edits, verified in FORWARD.diff and by the consumed ended audits, and was formatted, strict-Clippy clean and workspace-format clean in the recorded single A/B/C batch with full restoration to `ad511cc06` and source13 exact on every exit. The candidate packet pins the other 12 files at the same hashes as live, all re-verified exact today, so the whole effective candidate is fully applicable to the current other six changed files and unchanged context. This review does not apply the candidate. Strict Clippy on live `ad511cc06` still carries the five registered diagnostics, and permanent adoption remains INT's separate decision, for which this report verifies full source and config applicability.

## Affected evidence closure Q1033 through Q1039

All consumed once, with no history rewritten by me. Q1033 and Q1034 are recorded in the successor HANDOVER and CORRECTION-PROVENANCE, which bind the Root observation, the superseded `307ab3` manifest as unavailable, the S1 disclosure and the exact two-package request citation. Q1035 and Q1036 are consumed as canonical dispositions over the sealed recipes packet. Q1037 is numerically confirmed by my own manifest comparison. Q1038 and Q1039 are confirmed by my own byte counts and hashes of both report identities. The retained guard granularity remains boolean-only peer and config verification with resolved tools disclosed, exactly as the packets state, and no richer operand was invented.

## Acceptance criteria state

| Criteria | State in this review |
|---|---|
| A1 | Both cohorts are implemented and recorded passing in the canonical bodies at `:43363`. Recorded runtime evidence is consumed with its finite scope, not rerun. |
| A2 | Shell custody, authored declarations and the attributed refusal history remain distinct from generated declarations in source and assertions. |
| A3 and A4 | The lifecycle body covers both destinations, literal fields and shells, save and reopen, independent baselines and empty second comparison across eight rows. |
| A5 | Namespace and shell discriminators exist as named assertions cited above. Authored redundant declarations are retained at primitive and public levels. |
| A6 | Body, cell and control hooks plus nested and related owners are covered by the Q1028 four-context evidence and the cell alignment test at `:42720`. |
| A7 | Immediate atomicity, held marks, source refusals and error priority remain explicit in existing and new assertions. |
| A8 | This pass is clean. Strict scoped verification, refreshed meaningful compiled mutants against adopted source, HLD-final reconciliation, prepare and integration and all final riders remain pending and are not discharged by this review. |

## Nitpicks

### N1, reused diagnostic wording in the restorer body scan

`crates/rdocx/src/comparison.rs:20270`

The restorer reuses the error text `rendered properties have no direct Word body`, which originates in the paragraph-ledger helper at `:19562`, for a failure while parsing the published paragraph during envelope restoration. The refusal behavior is correct and conservative, and no semantic effect follows, but the message names the wrong context for this caller. Record only, no repair inside this review.

## Not found

Correctness produced nothing beyond the audited paths, including shared and split Field membership, zero-width and preserved descriptors, receipt ordering, reverse replacement offset safety and the equal-inheritance removal interaction with interleave. Contract produced nothing, including hook placement, stage exclusion for moves and synthetic owners, and signature conformance to the approved Q957 and Q958 contracts. Panics produced nothing. OOXML produced nothing, including unmodelled subtree preservation, child order, expanded-name identity, local shadows, empty-default handling and opaque attribute custody. Tests produced nothing, including a search for assertions that would pass on a reverted or equivalent-output implementation. Structure produced nothing. The prior pass 1 defect class does not recur, the ordinary terminal branches now transport within-owner displacements, and no equivalent omission exists in the cell, control or moved paths.

## Exclusions and pending debt

I did not rerun any test, lint, format check, catalogue or product binary. I did not repeat the ended audits' literal equation reconstruction, full controller-log authentication or unchanged receipt history beyond the identity and count verification stated above. I did not access held or retired trees, targets, saved executables or historical output artifacts, and I ran no process sweep. The Q1040 allocation and all finding registration belong to INT.

Remaining pending obligations are unchanged and explicit. Permanent candidate adoption decision. Strict scoped verification on adopted source. Refreshed meaningful compiled mutant sensitivity against final adopted source, with the seven recipes still unapplied and zero kills. HLD-final reconciliation at completion. Scoped completion, prepare and integration. Full workspace verification, hash49, seven samples, native and Word evidence, schema and oracle union, public binding and CLI surfaces, three-host SemVer, hosted CI and sprint review riders. No feature completion, status transition, dependency credit or final acceptance follows from this source review.

END OF PASS. Return to INT.
