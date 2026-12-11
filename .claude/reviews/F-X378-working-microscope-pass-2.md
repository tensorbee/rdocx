# F-X378, working microscope, pass 2

**Verdict: 0 defects, 0 smells, 0 nitpicks.** The earlier full-pass findings are resolved in the reviewed implementation and controls. This is a clean source review with explicitly incomplete acceptance. F378 has not passed its mandatory LOCAL gate and is not ready for provider completion or dependent release.

## Scope and independence

Reviewed `work/f-x378-codex` against Base `e1458886b5b40b87661d9d7bcadea21b1225726f`. The complete tracked implementation diff contains ten paths, 5,916 inserted and 323 deleted lines: the sole plan, field.rs, document.rs, comments.rs, template.rs and the five declared HLD files. HLD14 contains intervening canonical neighbor records as well as F378 intent. Those records are not newly attributed to this feature or authorized for wholesale replacement during integration.

Read the sole approved plan, progress, prior full pass1, the affected remediation assessments, actual source packets and all five HLD impacts. The prior full pass1 SHA-256 is `ad3718ec343142deed819544ba439a786f2e313026ce2fe12a9460ed2c4d261a`. Current plan SHA-256 is `746c598d65e6c37b26159c12b4bfd29d6394603781295ce8e1947734fcd13270`. Both sprint status records retain F378 in progress. Read canonical AGENTS, CLAUDE, WORKFLOW and microscope rules, plus generated risk-routing/HLD adapters and their canonical references.

The reviewer authored no F378 product code or tests. The reviewer previously drafted the original bounded Q118 style/numbering helper contract and supplied an earlier reference-handoff proposal. This pass independently assesses the actual implementation and consumer evidence. It does not present those unchanged authored contract decisions as a new independent design approval. Their prior different independent reviews and INT adoption remain the design authority.

| Source | Current SHA-256 |
|---|---|
| field.rs | `6a8bd1cf42d2ac5a36132a056ca4d3244b4d6aa614abdd6c3ed62b4010394763` |
| document.rs | `5c377dc2379de4d83a82bb88a5f0c3a0ef75458e2e249c887a6380403008e07f` |
| comments.rs | `2964e89d59de0642d25223ea7e176ec5baef3ef9a9ae8e8d92fc7dcbe87d0c9e` |
| template.rs | `21f0b0681bdf0e9467ea48dc6cd18a4e9905a8618b53d02712015ee81a8a3cc4` |

The complete production field diff and substantive document/comment helper changes were read, together with their shared callers and the actual aggregate predicates. The template addition is confined to the approved cfg-test setup. Existing F382 tests remain present. No new public method, export, module, shipping file, trait, feature or lower-layer dependency is introduced.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Prior findings and their resolution

Full pass1 D1 is resolved at `crates/rdocx/src/field.rs:7264`: the appended definition selection contains only newly reached note/comment owners. Header/footer owners remain in the physical roster without importing header-only pStyle/numId definitions. The real header-only discriminator at `crates/rdocx/src/document.rs:61750` checks absent returned dependency mappings, absent copied style definition and retained header references. It preserves F380 ownership. Its actual formerly failing G-F-N row now passes.

Full pass1 D2 is resolved by the complete new-owner own-identity allocation at `crates/rdocx/src/field.rs:7303`, keyed by actual original StoryId before final transport. Completed bookmark mappings are retained with existing A precedence, and each new owner keeps its own precedence when the cross-owner map is joined. New note publication and final comment reconstruction consume those retained maps. Final header transport consumes the complete closure. The actual note/header and comment/header fixtures bind copied definitions, literal target names, occupied host IDs, fresh control/drawing identities, full111 graph and parent linkage after save/reopen. Actual G-H-R and N-H-FOOT pass these conjunctive predicates. Equal generated strings are not used as original identity authority.

Full pass1 D3, existing Q1125, is resolved at `crates/rdocx/src/document.rs:62205` and `crates/rdocx/src/document.rs:62255`: the formatter control captures the actual pre-render scalar-bearing physical paragraph's typed ContentLocation and compares each callback to it. It retains path, ordered occurrence 0/1, count, graph and reopen checks. The actual formatter row passes. This is a test-provenance repair, not a change to callback semantics.

Q1134 is resolved at `crates/rdocx/src/field.rs:19482` using the real source_part, old_id and allocated id in the production REF note-copy initializer. The subsequent library compilation succeeds. The partial-tail same-Q118 finding is resolved at `crates/rdocx/src/field.rs:8142`, `:8305` and `:8325`: completed occurrences and unmatched pending fields are separate, pending depth/kind/path/stack/collecting/logical/per-carrier content are compared, and only completed occurrences enter edits. Both no-B and unrelated-B partial partners now actually pass without a new EOF admission rule. The earlier affected review `683dade4a1f62db285e372ed76950c51f37e12d3b81688b87ffd765519ddb3d5` remains applicable.

Q1132's unused marker-freshening helper is removed. Existing marker edits and the retained map consumer remain substantive and active. No suppression replaces the deleted dead helper.

## Correctness, ownership and error schedule

Original definitions and actual available storage/Source handles are retained before destructive pruning at `crates/rdocx/src/field.rs:6125`. The actual existing A operations remain ahead of selected-owner continuation at `crates/rdocx/src/field.rs:7250`. The approved partial829b schedule is the relevant phase-A premise, including its comment/story publication order. It is not silently replaced by the older Base schedule. No second old body insertion/drain, callback replay or old allocator replay was found.

The selected-owner closure at `crates/rdocx/src/field.rs:9874` retains actual story kind, owning part, physical storage/range/scope and original owner index/fingerprint. It seeds only selected relationships, follows qualified note/comment atoms to a finite fixed point, validates ordinary ownership and separates note kinds. Source-owned note parsing uses its real operation or an already completed reader result. Original note/comment model order is checked against physical owner inventory before selection. Unselected final-section and foreign same-local atoms cannot enter by numeric ID alone.

Actual Native body-only policy bypasses this new closure at `crates/rdocx/src/field.rs:7250`. The General Native discriminator calls the real public insert path and checks the empty late roster and retained old header. This does not enable F374's prospective policy. Rich traversal retains its external prohibition while General retains allowed external edges. Missing parts, graph ambiguity, opaque embedded renamed targets, signature and checked allocation errors remain real refusals.

The style planner at `crates/rdocx/src/field.rs:8977` records processed identity and nonidentity results and reserves completed values when appending new collisions. The delta definition merger at `:9782` prunes retained originals only against new note/comment payload, skips processed identities and applies source-keyed style references once. Numbering definition allocation at `crates/rdocx/src/document.rs:53968` skips completed abstract/instance identities and reuses actual old maps for shared abstracts. Fresh-call body rewriting remains in its actual wrapper at `:54108`. Existing append and fragment callers retain their own reservation, style merge, insertion and numbering sequence. No fabricated Document is needed to feed the new delta consumer.

The actual A-to-AMerge1 versus source-AMerge1-to-AMerge1Merge1 control and shared-abstract/nonidentity-numbering assertions reject early union or global cascades. Header-only selection is independently excluded. The concrete style/numbering and comment result records have actual fresh and appended consumers, rather than speculative abstraction.

The single comment allocator at `crates/rdocx/src/comments.rs:1282` keeps actual comment and paragraph maps, skips already allocated IDs and appends only new selected definitions/extensions. Final selection metadata follows original definition order while allocation chronology retains the A prefix. Definition owner remains separate from source main owner. Empty fresh selection returns no owner and empty maps before additional owner work. The continuation uses the retained real results instead of allocating matching-looking IDs again.

Earlier main/note references use original-occurrence correspondence at `crates/rdocx/src/field.rs:8313`. Kind/order, expanded physical path, field stack, current carrier path and actual completed A logical prediction precede target selection. Original A mapped to B stays B while original B newly owned by B maps to C. Completed complex instructions retain their actual first/full and later/empty carrier behavior. Relationship-bearing anchors keep their distinct existing policy. The original-target condition excludes A-owned precedence and changes only newly B-owned references. Definitions and general identities are not replayed on current output.

The selected-note continuation at `crates/rdocx/src/field.rs:7744` proves original kind/part/id and actual allocated destination identity. It obtains current physical owner geometry, checks closure-only root expansion before rebasing child edits and uses the current fullpart Source for scoped changes. This is source-valid geometry and operand flow, with actual old-note SourceSome runtime qualification still pending.

## OOXML, publication and panic assessment

`final_fragment_owner_edits` at `crates/rdocx/src/field.rs:8448` derives simultaneous edits from original source coordinates and checks bounds/nonoverlap. Part-local relationship import at `:8502` uses the actual original owner relationships and existing closure/copier/allocators. Namespace closure and fullpart source coordinates remain distinct from note owner ranges. Retained raw payload, aliases, foreign atoms and schema child order were assessed through the actual edit and publication paths. No supported new XML-preservation or ordering defect was found.

The final related-story path around `crates/rdocx/src/field.rs:7900` compares desired original-key output with actual A bytes before additional production. Existing host reuse remains immutable. A necessary change reserves a fresh owned copy, retains real identity/marker results and repoints only this operation's imported parent relation. Alias references share the new destination. Source-backed publication composes a complete part from genuine original same-operation Source, validates its physical frame and uses actual A destination bytes only as a publication precondition. It does not create authority from those bytes.

The deliberately unqualified missing-original-Source branch remains explicit around `crates/rdocx/src/field.rs:7950`. It is not approved as correct omission, public fallback or proven unreachable. Its reachability and required behavior remain acceptance barriers already recorded by the plan and prior review. This pass does not invent an executed counterexample or an additional finding merely because that domain is unavailable.

No-new-B bypasses the new reference census. A real empty reference edit set skips additional Source composition, reading and publication. The conditional final typed reread is tied to an actual changed main/parent output. Source-read/produce call order and budgets still need their actual deciding evidence across the required domains. Static conditionality alone does not prove that operational obligation.

General publication at `crates/rdocx/src/document.rs:42605` retains the unpublished candidate, companion-owner refresh, reopen and single commit. Python insertion at `crates/rdocx-py/src/document.rs:14491` retains argument validation, explicit candidate and held-view publication. Rich and template callers were traced through their distinct policies and Source/Bytes operands. A passing ordinary call does not substitute for the real template None context.

New indexing/slicing, optional-source extraction, note inventory selection and reference carrier spans were checked against their actual preceding count/range/lookup invariants. Constructor and parser assumptions were examined in context. No supported new panic, arithmetic overflow or identity-authority defect was established. This is source assessment, not all-input assurance or final resource qualification.

## Actual acceptance evidence

Read `.claude/scratch/F-X378-partial-reference-GREEN1-result-20261127/HANDOVER.md` first. Independently authenticated its three payloads against manifest `dafbcffac889b95833b8dee23de9f15c1467e859dc33272dc9f127e1d08492be`, then all 20 ordinary actual-attempt files. Checked three started/waited receipts, six raw stream hashes and all six exact 355-source/17-config guard records. All six source maps match current source. The actual Cargo descriptor binds the worker lib test profile and the body/catalogue executable. No binary or target was queried or executed by this reviewer.

Attempt `F378-BASE-20261127T151422Z-ad8d36ec`, owned session 63653, records LIB 0, catalogue 0 and body 101. The single exact aggregate visits all 32 distinct rows once, with 30 PASS and only T-LEGACY-0/S-NONE failed. Wrapper 0 is not body success. Both partial diagnostics are actual, at `03-BODY.stderr:1275` and `:1501`. N-F-END passes the main and earlier ordinary-note original-key, repeated-anchor, simple/split-complex, current-carrier, namespace and relationship-id-over-anchor assertions.

The previous failed compiler, microscope-remediation RED, old-reference RED and partial-reference RED remain historical evidence. Current source assertions were inspected rather than accepting aggregate totals alone. The actual direct returned-map observations and source-bound controls distinguish a transported graph from common wrong ID equality.

| Acceptance domain | Reviewed evidence and remaining limit |
|---|---|
| A378-1 ordinary selected stories | Four actual General rows, physical full111/definition/parent/relationship graphs, unrelated owners and donor bytes, save/reopen. New comment own identity and source3/generated3 collision controls pass. |
| A378-2 finite notes/comments | Kind-specific host collisions, repeated/transitive one-definition closure, actual style/list/maps and note/header anchors pass in ordinary mode. Old-note SourceSome remains pending. |
| A378-3 rich consumers | Separate outputs, combined sections and nested region occurrences inspect every actual output and copied occurrence, with source/template host preserved. |
| A378-4 template/context | Legacy 1/2, versioned, formatter and actual Some/B control pass their real assertions. T-LEGACY-0 and S-NONE still fail before required acceptance. No forced None or Generic substitution is credited. |
| A378-5 reuse | Existing equivalent leaf reuse and fresh owned header/repoint with retained old users and actual owner target predicates pass. This is not proof of every scoped reuse ingress. |
| A378-6 refusals/order | Qualified ordinary partial-count, direct/descendant external, missing owner/relationship, signature, opaque target and actual MAX late allocation controls retain rollback and real first Results. Old mandatory errors win their competing missing-owner partners. |
| A378-7 appended definitions | Actual old suffix/map prefix, source-key cascade, shared abstract, nonidentity numbering and copied note dependency predicates pass. Header-only work remains F380. |
| A378-8 installed public surface | Shared public Rust/Python call graph reviewed. Installed Python/runtime/typing and held-state parity are unrun final obligations. |

The sole LOCAL aggregate preserves all failures through a strict final ledger. Its source-bound test setup does not manufacture a successful Source or mark a caught setup failure as an expected product refusal. The actual S-SOME fixture proves its own real header B publication and saved/reopened note graph, not all required Source schedules.

## HLD and unresolved acceptance barriers

All five planned HLD files reflect the bounded physical roster, old A/conditional B schedule, original-key maps, retained own identities, safe reuse, Native exclusion and separate F380/F381 ownership. HLD04 explicitly retains incomplete-field compatibility and unproved scoped-comments ingress. HLD12 requires the whole exact32 and independently deciding Source/installed/final evidence. HLD14 keeps F378's provider prerequisites and does not claim completed downstream support. No additional unlisted HLD contradiction was found. Incoming neighboring canonical records must remain intact during integration.

The following remain required, without waiver or new source finding:

- T-LEGACY-0's known F341 owner-disappearance domain and S-NONE's genuine public context/callability qualification. The actual first errors remain physical-owner disappearance and comments-refresh lost actual Source. The required rows cannot be replaced by easier supported fixtures.
- Actual old-note SourceSome clone/current-fullpart publication, callable scoped-comments current producer after model-shape changes, generic missing-original-Source reachability and actual public None origin.
- Required no-new-work and old first-error Source observations, real operation/resource budgets, meaningful compiled mutations and remaining strict/scoped checks.
- Genuine full LOCAL32, normal prepare/integration and explicit provider checkpoint before F374/F380/F381 can consume completion. A clean microscope alone does not unblock them.
- Installed Python/typing, schema/Word, immutable 49 deterministic hash baselines, applicable archives/WASM/CLI, Source/resource/RSS/timing, hosted CI, three-host SemVer, F286 and final integrated sprint verification/review.

No completion, capability-status change, baseline rerecord, push, tag or dependency release follows this review. Only this report was written. END returns the worker report lease and control to INT, with no source, scratch, test, plan, status, Git, compiler, native, helper or Source operation executed or changed.
