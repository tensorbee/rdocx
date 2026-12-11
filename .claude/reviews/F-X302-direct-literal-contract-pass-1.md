# F-X302 direct literal contract, pass 1

**Preparation author**: Readiness, `s96_parallel_readiness`.
**Independent reviewer**: `cell_picture_review`.
**Scope**: The new direct-literal proposal only. This is not an independent review of this reviewer's earlier batch-B draft, an implementation microscope, design adoption or a runtime gate.
**Verdict**: 0 defects, 0 smells, 0 nitpicks in the reviewed source contract.

## Authentication

Read the complete 48-line proposal and current canonical F302 draft. Authenticated both manifest members and all eight declared current source pins by exact byte length and SHA-256. All matched. No candidate or canonical file changed.

- Packet: `/private/tmp/s961-f302-direct-literal-contract-closure-1`.
- Manifest SHA-256: `8b8ec17b1802f16b978d217cbf81a3ac5ef5a91a51a7f28def44872269cf9fd6`.
- Proposal SHA-256: `0264ff6b181620f634340ebdcd066bf56de18c663614547153738ad1799984c9`.
- Source pins SHA-256: `8a8800bc75b2966598847184950f902054c6f3b40fed4d112a2db3140879cdb7`.
- Canonical F302 draft SHA-256: `ea49e672acee634c660ca6323a66f85e8d9e538a189511e70c94d7c88b5903fe`.
- Actual placeholder source SHA-256: `865701d913c4d00d6a58a4cf266e93f8673c36989e24608fbc858c9f2fe1c26f`.

## Assessment

### Admission and true misses

The empty-pattern return remains before admission. The proposed admitting/admitted helper split preserves actual model admission once before either branch, then preserves the old clone/edit/conditional-install/disposal route on decline. The current sequence is at `crates/rdocx-oxml/src/placeholder.rs:46` and `crates/rdocx-oxml/src/placeholder.rs:64`. Proposal `REPORT.md:7` makes the extraction concrete rather than calling the admitting helper twice.

The no-hit proof is limited to an actual successful walk with no wrappers. The structural domain excludes wrapper, revision, control, hyperlink and non-Text run content before the optional walk. Actual traversal and projection order are at `placeholder.rs:1299`, `placeholder.rs:1316` and `placeholder.rs:1574`. Empty wrapper and removal lists reach no fallible removal at `placeholder.rs:1716` and `placeholder.rs:1964`. Skipping the old candidate and map therefore does not skip an admitted wrapper failure in this proposed domain. The existing all-false cleanup mask is real old work, not a semantic requirement that the new miss repeats.

### Positive matching and publication

Proposal `REPORT.md:11` preserves whole-stream search and declines the entire optional route before candidate mutation on a crossing or selected-run failure. Resetting item-local translation at the next run remains part of the retained canonical schedule at `.claude/plans/F-X302-design.md:190`. The proof is sufficient for the narrow one-Text-slot domain: the old search resumes after each replacement at `placeholder.rs:1101`, leaving the unsearched original suffix unchanged. Adjacent deletions, growth and replacement containing the needle do not require reverse edits or a retained hit list.

The shared splice retains the old first/last CharMapping interpretation on legacy callers at `placeholder.rs:1603`. Only the new qualified branch supplies the true single-item range. Actual direct path resolution and assignment are concrete at `crates/rdocx-oxml/src/text.rs:18600` and `crates/rdocx-oxml/src/text.rs:18952`. Existing `edit_run` still clones the selected run and propagates its actual result at `placeholder.rs:1522`. The original shared borrow ends before positive publication as expressly required by proposal `REPORT.md:12`.

### Optional storage and cumulative work

Proposal `REPORT.md:20` to `REPORT.md:28` charges the retained stream capacity, actual walk/path allocations and overlap with the old candidate and per-hit work. It does not call walk paths free, retain hidden hit vectors or claim that repeated string rebuilding disappears. For each selected run, the stated cumulative clone/rebuild payload sums follow the actual run clone at `placeholder.rs:1541` and splice allocation at `placeholder.rs:1625`. The exclusions correspond to all other heap-bearing CT_R members at `text.rs:9642`, while CT_Text contains only its text and preserve flag at `text.rs:1671`.

The candidate explicitly retains actual capacity checks, fallible optional reservation, checked arithmetic and pre-mutation decline. Failed or rejected allocations can still cost transient work. Its payload formulas are not allocator, RSS or public-total bounds. Concrete F295 work caps, observation transport and reservation-fault evidence remain pending in `REPORT.md:30` and `REPORT.md:44`, so this review does not declare those items closed.

### Raw, scoped and public routing

The ordinary typed-body route is the actual Native callback at `crates/rdocx/src/document.rs:50647`. The proposal names every other production call to the current helper and explicitly redirects it to the old admitting literal entry: infallible paragraph wrapper, fallible header/footer, raw textboxes, notes and no-context scoped blocks. Their present call sites are `placeholder.rs:41`, `placeholder.rs:3126`, `placeholder.rs:3204`, `placeholder.rs:3913` and `placeholder.rs:2564`.

The checked scoped adapter remains distinct at `placeholder.rs:1167`, including original Field registration before its candidate. Raw and note publication stay distinct: raw mirrored bytes can publish with count zero at `document.rs:51117`, while notes retain their count-positive rule at `document.rs:51026`. No raw inner paragraph becomes eligible merely because it looks like a direct paragraph. Body/header/flush/raw ordering at `document.rs:50624` and ordered pair semantics at `document.rs:49789` remain unchanged.

### Discriminators and limits

The multi-item `a` plus `ba` case rejects a joined-text rewrite that changes existing same-run interpretation. The sticky-space case distinguishes forward edits from reverse edits through the actual sticky assignment at `placeholder.rs:1634`. Both are proposed genuine predecessor observations, not existing passes. Cross-run, formatted, wrapper, raw, scoped and zero-count mirrored controls are explicitly legacy controls rather than new performance claims at proposal `REPORT.md:43` to `REPORT.md:46`.

All six reviewed aspects have zero additional findings: correctness, contract, panic/error handling, OOXML/source preservation, proposed discriminators and structure. No test, product import, parser, allocation fault, build, installed binding, CLI, oracle or timing operation ran in this review. The source contract remains subject to Root adoption, actual implementation and applicable local/final evidence. This clean bounded assessment does not complete F302 or approve unresolved F295 allowances.

## Findings

Defects: 0. Smells: 0. Nitpicks: 0.
