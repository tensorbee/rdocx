# F-X395, microscope, pass 1

**Reviewed**: full working implementation against claimed Base `4a269acfb5cc807b8c2030f4e6f8985231f3f96f`, 15 crate/test/HLD files, 3030 added and 336 removed lines. The worker plan difference is excluded because the sole canonical plan governs.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. END. Return to INT for normal remediation.

## Scope and identity

This is an independent full-feature source audit. This reviewer did not author F395. Canonical branch was clean `sprint/s96.1` at `bb3f6c08236793b4184d2a52996733dd615fe663`. Both shared execution tables identify F395 as in-progress, owned by codex. The inspected worker is `work/f-x395-codex` with its existing dirty implementation retained.

The immutable input is worker `.claude/scratch/F-X395-full-working1-20261125/`, manifest SHA-256 `7ea6c3073bcb6f7d72bb26683810a72b071aac7320f387b374754eb13bceee4b`. All 35 ordinary manifest members and every before/fixed image hash were checked. `FULL.diff` is `81a72c1f8cbb2c467474004f9480ae59f454f2005e6a119944c40ed6972503d8`. The canonical plan and its snapshot both hash to `3d8be662c7e117de8622b754ae1fb12700f9810744f3ca747fc90aa49d6af0cf`.

Code and HLD citations below refer to the complete `fixed/` images in that packet, unless explicitly identified as Base or unchanged canonical source. Lower text is `70fd5b1c8611e7e9d696462beaf89d0951055424baf51adcfa4cda93ba730fa1`. Engine is `591d897dcd2c9e9a36442eee5780173a9c54c6a9bdb33aebee188de215709a1a`. HTML lib is `edf2eb8040f5b50d7b82651644372d6d3319bd497c2a8324c69bc40acdcf7503`.

Read the custody standing rules, repository instructions, canonical workflow and microscope command, sole plan, worker progress, full-source and completion-source handovers, relevant prior contract/implementation assessments and cited HLD sections. The original A1 through A9 and the adopted Q934/Q936/Q937/Q940/Q959/Q972 amendments govern. Historical prepared-arena, registry, index and sequence proposals are withdrawn. The RTF optional-hyphen implementation and its tests are already integrated F396 material present in the worker Base-relative diff. F395 owns the receiver diagnostic adaptation, not that behavior.

## Defects

### D1, newly expanded revision Field carriers lose inherited formatting

`crates/rdocx-oxml/src/text.rs:18628`, `crates/rdocx-oxml/src/text.rs:18598`, `crates/rdocx-oxml/src/text.rs:18568`

The selected insertion or moveTo clone now projects its semantic paragraph through `append_accepted_inline_paragraph`. That invokes the ordinary direct-Field expansion. This expansion appends the source result runs without merging `run.properties`. Only the direct `SdtContent::Run` arm performs that merge, at `crates/rdocx-oxml/src/text.rs:18711`.

A valid discriminator is an imported insertion or moveTo containing an unchanged parsed simple Field. Materialize its existing semantic paragraph, set that actual carrier run's bold or Code properties, and leave the result child properties unspecified, with a second child explicitly disabling bold. The Field remains unchanged and eligible for source expansion. Base default projection retains the carrier through `accepted_paragraph_runs`. Its HTML Field route inherits the carrier properties and lets explicit child properties override them. The changed default projection instead discards the carrier and returns child properties alone, so the unspecified child loses its inherited formatting. SDT paragraph descendants reaching the newly changed default paragraph route have the same problem.

The unchanged consumer proves why the difference is observable: `crates/rdocx-html/src/emitter.rs:360` merges parent and child properties, and `:384` passes the carrier's effective properties into the prepared Field result. After flattening, that parent is unavailable. This violates the explicit newly expanded carrier inheritance rule in `.claude/plans/F-X395-design.md:75` and A9. Existing direct expansion behavior is not permission to regress the newly expanded default revision route.

The new HTML test assigns outer properties only to the direct SDT run branch, at `crates/rdocx-html/src/lib.rs:2160`. The materialized revision test exercises Field cache states, at `crates/rdocx-oxml/src/text.rs:48649`, without assigning carrier properties. Those fixtures do not distinguish this defect. Repair the newly expanding owner paths while preserving the contract's existing direct-branch behavior. Require actual old/fixed effective consumer observations with unspecified and explicit-false child properties. This is a source-supported finding, not an executed RED result.

### D2, HLD10 omits the approved namespace and receiver contract

`docs/hld/10-bindings-spec.md:156`, `docs/hld/10-bindings-spec.md:5448`

The accepted-view paragraph remains unchanged and the only HLD10 addition describes exporter handles and original layout parts. It does not describe retained paragraph namespace frames, qualified versus opaque wrapper selection, absence/default constraints, intentional lexical root declarations, or the added `raw_run_wrapper_content_in` receiver. The complete fixed HLD10 has no declaration or explanation of that method or frame transport.

The adopted contract explicitly requires this named accepted-view paragraph to state frame transport and lexical qualification at `.claude/plans/F-X395-design.md:325`, and requires public compatibility/HLD10 accounting for exactly the additional lower method at `:344`. The shipping implementation adds that method at `crates/rdocx-oxml/src/text.rs:19102` and changes paragraph serialization at `:22781`. The missing specification is therefore an unimplemented approved HLD obligation, not a request for extra documentation scope. Describe the actual receiver membership/Option semantics and namespace preservation behavior in the existing designated HLD10 sections. Integrator F321 accounting remains separately due before completion.

## Smells

0 smells found.

## Nitpicks

0 nitpicks found.

## Acceptance and test assessment

| Criterion | Source and available evidence | Remaining limit |
|---|---|---|
| A1 | Child descriptors are registered and remapped with actual result runs. Direct lower, real HTML/Markdown and Native/EPUB fixtures assert literal exclamation, label and destination | New final-source controls remain unrun |
| A2 | Direct, wrapper, SDT, insertion and moveTo paths share the append policy. Selected revisions materialize one clone with the actual reader context. Deletion/moveFrom remain excluded | D1 prevents full semantic closure for newly expanded paragraph carriers. The fourteen nested observations do not prove every nested formatting combination |
| A3 | Registry slot identity, first covering child span and enclosing-link precedence are explicit. New HTML fixture distinguishes equal labels with different destinations and suppresses an empty link | New body uncompiled and unrun |
| A4 | Existing Field consumer preparation and special-character policy remain. Direct SDT expansion merges explicit false properties over its parent | D1. Exact original character/code controls and the new inherited-Code consumer body still need their planned execution |
| A5 | Export joins use returned link axes. Layout uses original paragraph parts and local counters instead of exporter vectors | New joined/cell/block HTML body and advanced origin test remain unrun |
| A6 | Unchanged-source eligibility remains guarded. Current materialized revision state is cloned rather than replaced by stale raw input. Fixtures compare model, bytes, paths and snapshot/current reads | New locked/current layout combinations remain uncompiled and unrun |
| A7 | EPUB ID inventory now reads the same accepted view as rendering. All four Native diagnostic callers pass the actual receiver member. Native fixture asserts two safe destinations, missing/unsafe controls, RTF/ODT characters and save/reopen | Existing bounded Native/EPUB evidence does not establish native Word parity or all exported states |
| A8 | Ordinary borrowed fast path, original static helper, scalar fallback and real typed-materializer-error fallback remain represented | New authored/borrowed HTML control remains unrun |
| A9 | Original parts retain actual nodes, source-runs Field indices and per-part scalar counters through one shaping pass. Receiver geometry/navigation/equations/bookmarks remain separate. Anchored drawings carry exact output ranges for original textbox binding. Joined output bypasses single-owner cache and paint relabeling | Actual P/Z/Q and twelve stored/computed owner/join cases passed on the production-equivalent Q972 epoch. New six-state current/locked test and anchored textbox/navigation/cache test remain uncompiled and unrun. D1 also applies to exporter formatting |

Reusable evidence retains its actual epochs: lower14 manifest `d9d13a3143b722a0ba63e08fe9a94dc142089947570be7372a2986bc344ac90b`, Native/EPUB manifest `f7ee48074f465ffb8c18134adfc3a2eff6a64f59a6b1b647c5948da4f26c0523`, and corrected Q972 layout manifest `afc3aed1d8c748c56440197cf8c8395395b79ccfbb890359f0d6fe05378f6b9d`. The completion-source packet binds their unchanged producer/test applicability. INT confirms CHECK, fresh LIB, exact catalogues, P/Z/Q and all twelve A9 combinations passed for Q972. They are not executions of the three new test tails. No new eleven-body batch has run.

The ten mutation recipes remain unapplied and uncompiled, with zero kills. A plausible counterfactual is not actual mutation evidence. All original failing premise, compile and provenance epochs remain historical failures with their unvisited assertions unqualified. Scoped verification, meaningful mutations, prepare/integration and final integrated riders remain pending. No issue or contributed PR scope was substituted or dropped.

## Not found

- Correctness: no additional source defect found beyond D1. Descriptor metadata and rebased ranges travel with child runs. The actual receiver owns raw wrapper interpretation.
- Contract: D1 and D2 are the findings. The additive doc-hidden API has the approved signature and direct member/nonmember semantics. Its pointer membership is not used to grant Source authority.
- Panics: no additional finding. New projected and part indices derive from the same local producers. The sole joined Some caller constructs nonempty parts. Anchored range checks precede slicing. Private invariant expect/unreachable branches do not introduce an identified untrusted-input panic.
- OOXML: no additional finding. Actual namespace scope, missing/default bindings, local shadows and recognized namespace-valued attributes are traced through the shared raw-use walk. Complete-frame paragraph output is staged before publication. Captured wrapper bytes remain verbatim, and current members do not bypass existing checked Source/publication guards.
- Tests: the carrier-formatting gap is recorded with D1. Inspected assertions discriminate link loss, destination collapse, wrong offsets, stale cache, opaque promotion, wrong original nodes and missing physical/source preservation. Pending tests are explicitly pending.
- Structure: no additional finding. New helpers and private transports have real callers. No new trait, generic parameter, module, crate, flag or framework appears. Ordinary table constructors preserve the existing override through Some, and paginator production is unchanged.

This pass ran no Cargo, runtime, historical executable, network, Docker, process inventory or cleanup operation. It inspected ordinary source and custody artifacts only and wrote only this review file. It does not certify feature completion, external rendering/schema/native parity, the 49 hash baselines, full workspace/binding/package checks, CI, SemVer or release readiness.
