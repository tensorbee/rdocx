# F-X387 forest coordinates contract pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

## Scope and provenance

Independent bounded assessment of the six-payload FOREST-COORDINATES1 representation proposal, not a whole upper implementation review. I authenticated every manifest entry, handover SHA-256 `8808167064b2459d6facb25970cd1dd483f0dfc5e0a3e4c7b8ebf8c72a34be82` and manifest SHA-256 `1ec2d06ed5b91443d167ae7332b1a74fc95e786998046b57eb29b9477feab675`. The preserved approved plan is `c76b69d7`, live START is `6b892be1`, and the separately preserved uncompiled candidate is `25f4607d`. I did not author this proposal or candidate. Branch/status, current in-progress status and the governing private coordinate contract were inspected. No product, helper, compiler or runtime was executed.

## D1, specify the generated opening's byte rebase independently of the child ordinal

`.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/PROPOSAL.md:28`

The selected `owner` is the original result interval, but its current source view begins with a newly generated paragraph opening. The proposal specifies the forest element-path rebase at line 30 while retaining `opening_added` as the independent namespace-insertion scalar. It does not specify which operand subtracts the complete generated opening from child byte spans before adding `owner.start`. These are different amounts. The original result interval contains no paragraph opening at all.

The actual child coordinate consumer subtracts only `parent_coordinates.opening_added` and rejects any resulting end beyond `owner.len()`. Thus merely applying the stated ordinal transform leaves a selected nested child shifted by the generated opening, or makes an otherwise supported final child lose its coordinate observation. The original namespace-only definition is explicit in `.claude/plans/F-X387-design.md:3358`. The executing byte conversion is in `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/comparison.inflight.rs:4313`. The substantive writer already has the exact generated opening and selected result end, without another parse, at `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/comparison.inflight.rs:29557`.

Complete the bounded contract with the exact byte equation for both modes. A minimal option is to define the existing scalar explicitly by mode: namespace-only growth for a real owner, and the actual generated opening length for a result forest, with each extracted real child reverting to its actual namespace-only growth. Alternatively name an equally concrete existing framing operand and its transport. Preserve checked arithmetic, pending-after-old-success behavior and no fabricated arena. State the subtraction before adding the selected original interval base, and include unequal generated opening lengths and final-child bounds as discriminators. No new parser or Source authority is necessary. The framing handback proposed at `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/PROPOSAL.md:32` provides the real producer facts, but its current wording does not yet bind them to that consumer equation.

## Other assessed material

The explicit forest flag and first-child ordinal are justified. A simple result after a direct fldData begins at child 1, while a complex result begins after the actual selected separate span within its enclosing sibling sequence. A byte interval cannot supply those element ordinals. The existing parser already enumerates the relevant spans before its full successful Result, so recording those facts there can avoid a new census. See `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/comparison.live.rs:28730` and `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/comparison.live.rs:28824`.

The two substantive result consumers are real, including separate original/edited roles. Their current result-origin records and generated wrappers do not establish a fresh Initial arena. Preserving actual parent ancestry, adjusting only the first retained forest component, retaining deeper indices and resetting extracted real-child mode is an appropriate bounded path rule. See `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/PROPOSAL.md:11` and `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/PROPOSAL.md:30`.

Operation-local owned scalar facts require no reader lifetime extension, public API, model clone, new XML parser, Source enrollment or quota. The proposal charges descriptor copies, paths, transforms and optional return storage, retains inactive None behavior and keeps inability pending until the existing owning policy correlation. These are appropriate constraints, subject to the complete caller/initializer freeze and actual tests still required. See `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/PROPOSAL.md:32` and `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/PROPOSAL.md:36`.

The separate revision-result producer must retain its genuine revision/model/raw-slot association. The proposal correctly declines to obtain that association from a forest flag or XML equality and explicitly preserves the outstanding supported-path obligation. This pass supplies no approval of an invented revision coordinate, nor closure of that separate route. See `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/PROPOSAL.md:46` and `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/comparison.live.rs:12982`.

## Remaining qualification

Resolve D1 before applying this representation. Exact signatures, all initializers and actual role-local coordinate acquisition must be frozen and independently assessed before compilation. New directed forest/path/byte/work controls remain unauthored and unrun. All27, 2134, A1 to A12, 44, Q195, full upper implementation review, LOCAL and final riders remain mandatory. No lower nineteen-body result is promoted to forest or upper runtime evidence. See `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/PROPOSAL.md:42` and `.claude/scratch/F-X387-upper-implementation1-20261129/FOREST-COORDINATES1/PROPOSAL.md:48`.

END.
