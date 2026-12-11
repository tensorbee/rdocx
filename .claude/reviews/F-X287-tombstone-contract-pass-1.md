# F-X287 tombstone contract review, pass 1

Verdict: the frozen technical amendment needs correction before adoption. Two contract defects, zero smells and zero nitpicks. This is an independent contract review, not an implementation microscope or a product qualification result.

## Scope and authenticated inputs

Read the complete approved F287 plan, the proposed complete plan through its exact canonical-relative delta, preserved F272a section 3.7, the amendment and the source-only edge note. Checked the existing consumer and append paths only to resolve the contract questions. No production candidate was audited or changed. No product, build, test, SDK or native operation ran.

| Input | SHA256 |
|---|---|
| `.claude/plans/F-X287-design.md` | `c6d2c465e0f8b19d70090a10ed095a4eb3617e7736804c99cf50133b05aa5296` |
| `.claude/plans/F-X272a-design.md` | `5f87dc30804a834179ffc817dd16d44fc9f64c60e64aaafd18c2130462ab3fee` |
| `/private/tmp/rdocx-s961-f287-implementation-1/TOMBSTONE_PLAN_AMENDMENT.md` | `d29397acec999a6fd51d0bcf82ae1dde47699ffafa7cbc7ff911fc5a708e76d7` |
| `/private/tmp/rdocx-s961-f287-implementation-1/F-X287-design-proposed-tombstone.md` | `1e5d94197bd477688ca96ae7cc20ac4d9f794f76911c0999eb37eed33403327e` |
| `/private/tmp/rdocx-s961-f287-implementation-1/F-X287-TOMBSTONE_PLAN.patch` | `a7bb7071dac6a7c8c9cc6c5cdf83f187c1a7b7609982c87bac11fae746f46788` |
| `/private/tmp/rdocx-s961-f287-implementation-1/TOMBSTONE_CONTRACT_EDGE.md` | `893fed1151d1135416382351822f0cd25239ca911aeeeb7cbc550ce1ccc7dd6b` |
| `/private/tmp/rdocx-s961-f287-implementation-1/TOMBSTONE_PROPOSAL_PLACEMENT_ERRATUM.md` | `f7ac07c1e28f6064a8a05aaccfa2e4d418dae64efb685ee80abd48c95a612af7` |

All 59 literal A430/G430 rows are byte-identical between the approved and proposed plans. The actual diff contains only the draft-status change, live-predicate clarification, C1 insertion, T9 and its checklist entry. The original45A/14G, Q28, narrow approved legacy disposition, public signatures and five-file HLD worklist remain present.

## Findings

### D1. Lost-pair conversion does not close selection against the pre-render live unit

The proposed transition captures validated endpoint metadata, then relocates an empty B when a selected paragraph/table/container removes its pair. Its condition is selection of the container, not complete selection and completion of the bound custody unit. It does not separately require an unselected live unit to retain its actual reference interval and positive binding. See `/private/tmp/rdocx-s961-f287-implementation-1/F-X287-design-proposed-tombstone.md:121` and `/private/tmp/rdocx-s961-f287-implementation-1/TOMBSTONE_PLAN_AMENDMENT.md:24`.

This distinction matters for an N-lost live V1 unit inside a separately selected removable row/container. The proposal allows an empty B with no N to read as ownerNone, and the root role is always ownerNone. Consequently, an after-state read alone cannot establish that such a transition did not erase an unselected live binding while its actual note work remains. The affected role rules are at `/private/tmp/rdocx-s961-f287-implementation-1/F-X287-design-proposed-tombstone.md:112`, `:113` and `:130`.

The unchanged source shows why selection of a container is not the same predicate as selection of a unit. Custody selection counts the unit's actual revision metadata at `crates/rdocx/src/comparison.rs:4879`, including the valid zero-selected case at `:4895`. Table removal uses selected row markers at `crates/rdocx/src/revision.rs:3064` and removes the whole table at `:2628`. These are source facts, not a claim that the proposed N-lost fixture has executed or been admitted. The preserved complete/partial/none selection contract is explicit at `.claude/plans/F-X287-design.md:400` and `:412`.

Close the transition predicate against the actual pre-render unit: distinguish already completed tombstones and fully selected units from live unselected units, and require preservation of every unselected live unit's actual binding or staged refusal before publication. Include the bounded outer-container versus inner-unit selector discriminator with N lost. Do not let a reread of an ownerNone after-state supply the missing proof. This is a contract correction, not an observed product failure.

### D2. Terminal-only reader placement is not closed for multiple retained pairs or ordinary appends

The root role requires a matching empty pair immediately before the final sectPr or body close. Identity matching additionally requires a terminal-body role. See `/private/tmp/rdocx-s961-f287-implementation-1/F-X287-design-proposed-tombstone.md:113`, `:123` and `:133`. The proposal does not define a plural terminal sequence. If two completed units lose their only container while a third unit remains pending, both P votes must survive, but only the last pair can literally be immediately before sectPr. The retained multi-unit obligation is not new: `.claude/plans/F-X272a-design.md:321`, `:331` and `:340` require every retained tombstone to remain in the open part's vote set.

A terminal-only reader also rejects an otherwise unchanged pair after an ordinary body append. `Document::add_paragraph` appends to body content at `crates/rdocx/src/document.rs:39244`. The underlying paragraph and table methods append at `crates/rdocx-oxml/src/document.rs:13237` and `:13242`, and the writer serializes content in order before sectPr at `:13626`. Thus an appended paragraph can legally follow the earlier root pair. The frozen proposal promises preservation through unrelated body edits at `/private/tmp/rdocx-s961-f287-implementation-1/F-X287-design-proposed-tombstone.md:142` without closing this eligibility change.

Specify reader eligibility separately from the writer's insertion position. Close zero/one/many pair grammar, endpoint adjacency and non-overlap, retained/new pair ordering, part-local collision handling, and identity after an ordinary append. The separately authenticated `TOMBSTONE_PROPOSAL_PLACEMENT_ERRATUM.md:5` proposes a direct-child-before-sectPr reader rule and recognizes this lifecycle case at `:7`. It is a remediation input, not a change to the reviewed frozen proposal or an adopted clean contract. No runtime result follows from that erratum.

## Other assessed boundaries

No additional defect, smell or nitpick was found in the retained-N rule, the live versus completed positive-binding distinction, endpoint-only cleanup, namespace closure requirement, staged reread/publication requirement, unchanged public API or stated HLD allocation. Those remain unimplemented contract requirements. In particular, completed direct-paragraph intervals require no actual owner/reference work, and pending collapsed-N shapes refuse under proposed C1.

Related-story fallback is not classified as a separate speculative-domain defect. Existing reference discovery explicitly includes admitted non-note revision stories at `crates/rdocx/src/comparison.rs:4219`, and marker discovery maps header/footer/comment and other existing story kinds at `:4523`. This establishes an existing inventory domain, not successful related-story relocation, schema admission or native behavior. Any implemented relocation still owes the same actual-owner, namespace, collision, source and after-state checks.

## Evidence and remaining debt

The sole-container/unused-normal6 candidate is explicitly unperformed in `/private/tmp/rdocx-s961-f287-implementation-1/TOMBSTONE_CONTRACT_EDGE.md:11` and proposed plan `:141`. No opening, listing, resolution, zero-body or root-role success is inferred. The source-schema fact reported by Root is distinct from actual SDK validation, as proposed plan `:115` states.

Retain the actual A/B/C design-fact observations and all old failures. Current implementation RED/GREEN, new-output native families, maximum37-character native proof, SDK3.0.1 Office2019/Office2021 all-errors validation, selector/held/atomicity coverage and final installed/typing/package/WASM/hash/sprint union remain pending. This review changes no provider status, review allowance, plan, source or acceptance result.

## Source identity for bounded factual checks

- `crates/rdocx/src/comparison.rs`: `f5cf4145f3b61714972e722b39c547d98e4f72fb355874928584a62fbb8eafc8`
- `crates/rdocx/src/revision.rs`: `9126344d576cfce383ac63e56425a17c2e773e122a30039a04466133db444aae`
- `crates/rdocx/src/document.rs`: `b08fbfb2e3768adf9c1cf8e4a6e5e2911fc5a7226724f5cc9a9a3bf5ed7e3be8`
- `crates/rdocx-oxml/src/document.rs`: `e9ed3cbf18daadbcf5abad95440d9e083cc607203251b21a9936022c7ea70998`
