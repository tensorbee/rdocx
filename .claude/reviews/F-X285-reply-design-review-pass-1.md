# F-X285 reply design contract review, pass1

Verdict: one design defect, zero smells, one nit. Close D285-R1 before approving R1. This is an independent review of Root's proposed contract, not an implementation microscope, feature completion or approval of the earlier source-only packets.

Reviewed full `.claude/plans/F-X285-design.md` and its working diff at canonical305417fce60839f71d6642224d9c8729d5d42114. Plan SHA256: `5b36bee3703e1688f0da795a85facac770366fe0b19a16bfe9f90ea995f0844d`. Root retained the sole plan/source writer role and paused canonical writes for this pass. Only this review file was written. No tests, imports, builds, profiles, timings, network or product edits were performed.

## Defects

### D285-R1, bind cross-consumer agreement to one actual input and state

`.claude/plans/F-X285-design.md:177` requires Native, installed Python and CLI result agreement, but its execution mapping at181-183 only names separate existing carriers. It does not bind those consumers to a shared input ZIP/state, common reply arguments or common expected source/error observations. The cited CLI test constructs `Comment target` with its own dates (`crates/rdocx-cli/tests/integration.rs:3871-3877`), whereas the Python metadata carrier constructs `alpha beta` and patches its reference (`crates/rdocx-py/tests/test_core.py:17264-17278`). Their independent success is valuable route coverage, but does not compare the same source through the three consumers as required by `.claude/WORKFLOW.md:105` and `.claude/skills/differential-testing.md:98`.

Required bounded correction: name one actual shared input subject and starting state, exact parent ID/author/date/initials/text, and the common Native/Python/CLI projections to compare after reply and reopen. Bind at least the selected successful direct-run subject and relevant common refusal subject to exact outcome/error and unchanged-input observations. Retain Python-specific held/fresh scope assertions and CLI-specific file-publication assertions as intentional consumer differences. Existing case carriers may consume the same prepared bytes without a new helper/API/test binary. Do not replace the original factory, add a broad matrix or infer missing consumer evidence from a Native pass. The plan may keep the other existing carriers as applicable retention controls.

## Smells

Zero. The actual R1 mechanism is bounded and local. It adds no source reader, persistent cache, public surface, iterator abstraction, generic or new product file (`.claude/plans/F-X285-design.md:152-162`).

## Nits

### N285-R1, remove the stale current dependency statement

`.claude/plans/F-X285-design.md:52` says F284 remains pending, while8 and191 correctly record the completed actual provider. The later explicit statement prevents a dependency waiver, so this is a wording nit rather than an implementation blocker. Reconcile the current Dependency readiness sentence with the actual provider checkpoint while preserving the original prerequisite and final-debt distinction.

## Contract checks with no additional findings

- Exact eligibility and fallback are coherent. Empty actual control and revision vectors leave only ignored Wrapper boundary owners. The old builder emits exactly `[Run(i)]` for each direct vector entry, and the resolver returns that same run (`crates/rdocx-oxml/src/text.rs:17268`,17907,18600). R1 keeps the old recursive loop for every nonempty vector, including invisible or malformed placements (`.claude/plans/F-X285-design.md:154-158`). Raw wrapper probes and their swallowed local errors are explicitly distinguished from mandatory Source work at160. No raw-marker-index eligibility is allowed at162.
- Caller closure is concrete. Current reply_boundary consumes temporary paths only to obtain CT_R, preserves the same accepted ordinal/reference checks and returns location plus ordinal (`crates/rdocx/src/comments.rs:3258-3286`). StoryRunPosition104 has no recursive path. The caller2033 drops the read before reserving ID2037 and mutating the anchor. R1 names that exact invariant at156/158. No unavailable path constructor or new public API is required.
- Native staging, Python Conservative preparation and CLI complete-document publication remain actual callable paths (`crates/rdocx/src/comments.rs:1899-1934`, `crates/rdocx-py/src/document.rs:16757-16779`, `crates/rdocx-cli/src/commands.rs:1716-1741`). R1's signatures and preserved None/empty/metadata/refusal policy match those paths at166-168. No numeric conversion, XML placement or new imported-state policy is introduced.
- A285-7/8 and179 demand actual builder-call observations at the executing call site, positive old work, retained recursive fallback work, semantic checks before work assertions and sensitivity when the branch is removed. This is a genuine proposed work discriminator. It does not claim allocation counts, charged reader reductions or speedup. Its instrumentation and actual RED/GREEN remain future work, not proof supplied by this review.
- A285-9 keeps namespace/source/index mismatch, duplicate/wrong-position/missing/nonmetadata references and first-error atomicity explicit. Actual earlier refusal on an unadmitted namespace subject cannot be credited as successful admission (`.claude/plans/F-X285-design.md:176`). This is compatible with retaining the unsafe-filter investigation without adopting it.
- Fixed implementation/test scope and HLD03/12 are definitive (`.claude/plans/F-X285-design.md:96-97`,185). The design prohibits OXML traversal, binding implementation, document.rs, scanner and Source-guard edits. F291's overlapping files/HLD lease must end before claim at191. No hidden formal dependency is added to the sole F284 edge.
- Original79flat/5linear/both407, exact437/445 and full seven-route F276 obligations remain at21,42-48,62-69 and193. New work proof cannot complete F285 or qualify final numbers. Separate pending F295-F308 capacity/design work is not adopted at137. Final ordinary-source artifact, full/risk/native/typing/archive/hosted/WASM obligations remain pending by actual applicability at189. Hash/pixel changes are not authorized.
- Compilation, actual source-sensitive RED/GREEN, installed consumers, error/ownership output and elapsed benefit are correctly unperformed. This design review grants no implementation or timing lease (`.claude/plans/F-X285-design.md:146`,193).

## Reviewed source identities

| Source | SHA256 |
|---|---|
| `crates/rdocx/src/comments.rs` | `dc6c589f568e270afe5a03c67c897a1d88ba5f877c7c65965de2485dc69581b5` |
| `crates/rdocx-oxml/src/text.rs` | `15e1cac011906adbcdd1be1da022dec85bd0ebac5cdf4d181279dd188d171854` |
| `crates/rdocx-py/src/document.rs` | `c2979bd93d7e8deeaa0c48a2da0b8ccf6e4883f69f997d060f088aeeb618e5d9` |
| `crates/rdocx-cli/src/commands.rs` | `5de001e8fb18a6c2e3c6263bd463bb6ff7738496041fad8ad04de9be47a70bd2` |

Pass ends with this file. Root owns any plan remediation and later independent successor review. F291's moving implementation was not reviewed.
