# F-X296, implementation, pass 1

**Reviewed**: Independent static `/microscope F-X296 --working` over worker `work/f-x296-codex`, HEAD `aad6114b42c3439e940a31ddca29f82800eeb37f`. The F296 increment is `git diff HEAD`, 12 files, 4,188 insertions and 550 deletions. Eight Rust files and the four approved HLD files are included. Immutable claim Base remains `1f0a14f562b93432616abee2fd0f0c5c83199f40`. Upstream F302 implementation already in HEAD is context, not attributed to F296.

**Verdict**: 0 defects, 0 smells, 0 nitpicks found by this static pass. This is not a scoped gate, runtime approval, F295 composition result or feature completion.

## Defects

Zero defects found.

## Smells

Zero smells found.

## Nitpicks

Zero nitpicks found.

## Contract and custody

Read full AGENTS.md, CLAUDE.md, WORKFLOW.md, microscope command, canonical risk-routing, hld-discipline and differential-testing references. Read the full approved F296 plan, existing ignored progress record, the three retained design-contract reviews, the later Word consumer source review, relevant HLD03/04/10/12 sections, current source and retained local outcomes. Worker CURRENT_SPRINT and BACKLOG both identify F296 as in-progress. The plan remains approved, SHA256 `e296abd8c8df466b5e1df3877fc92b8759b020cd375ce6e5267c4f342183674c`.

I did not author the product or fixture changes. Only this private review file was written. No compiler, test binary, product parser, native application, oracle, timing or memory operation was run by this reviewer.

All 4,626 current tracked inputs authenticated to `/private/tmp/s961-f296-field-dispatch-fixture-preparation-1/CURRENT_INPUTS.json`, SHA256 `83d167050eb2455bb48814aeb1a522b3f0656cfaacf11b7e718a231402c90a35`. All 16 members of that packet authenticated. Current Native document source is `afcba66ad03e3c431414ff3b6c66346dd961e18a8eefa589c6c142fa686a5867`. Authentication is a static byte check, not execution evidence.

## Scalar physical correspondence

No correctness, contract, panic or OOXML finding was identified in the new scalar mechanism.

`crates/rdocx/src/document.rs:41024` keeps staging, actual facade selection and writer before the complete initial owner scan. `:41048` retains the entire first legacy route. The retained reader at `:23206` still performs body discovery, direct-item reading and the second full owner scan in their original order. A target behind an unrouteable earlier owner still encounters that error. Optional map construction at `:23579` can inspect and decline a later unrouteable owner without raising its error early.

The effect latch is set before actual CT_Sdt, CT_Revision and nonempty simple-field dispatch at `:17965`, `:17971` and `:17979`. The complex-field candidate dispatch is separately latched at `:20821`. The latch follows real admission calls, including false admission, and is not inferred from Field presence or lexical markers. Empty simple fields keep their actual no-dispatch short circuit. Start and Empty scanner callers propagate the same latch. Other callers use None with their original include-special choice.

Only zero actual dispatch enables retained inventories at `:23262` and their use at `:41055`. Any dispatch retains the old scan/nth path. No source receipt, Field ID normalization, synthetic identity increment or optional-metadata authority was added.

`physical_cell_addresses` at `:24026` reserves its stack/output/child vectors fallibly. It emits each physical cell before nested content and pushes forward children in reverse for preorder. Table and row control qualification at `:24062` and `:24107` rejects nonmonotone or out-of-range boundaries throughout the affected item. Equal boundaries preserve vector order. This agrees with the old nth/count traversal on the qualified domain, while invalid count holes decline the whole optional view.

The real first mutable gateway at `:41104` still retires the staging candidate's opening proof before address capture. Raw addresses are compared inside that same live candidate, never dereferenced or retained. An unavailable view at `:41130` restores the current owner's original route when necessary and then its original nth traversal. An in-range view with no ordinal cell agrees with old nth absence rather than inventing a cell.

Selection at `:41169` drops optional metadata, reacquires the actual facade count and retains source-range reads, source-order sorting, modeled/source cardinality, paragraph bounds and final checked snapshot. `crates/rdocx/src/table.rs:3531` obtains that count through the same inner paragraphs Vec and len as the old selected-cell count. The plural locator remains separate.

## Allocation and private observations

No panic, accounting-authority or structure finding was identified.

The eight actual L reserve statements are at `document.rs:23599`, `:24037`, `:24081`, `:24123`, `:24159`, `:24179`, `:24209` and `:24245`. Production requests use checked lengths where sums are required. The test seams replace only additional capacity requests and observe the real reserve result. Route/output capacities transfer to their real owning scopes. Stack and temporary child charges unwind through RAII, including the preserved `_stack_charge` guard. The capacity ledger at `:23358` uses checked arithmetic and explicitly invalidates overflow, unfinished attempts and abandoned windows.

The seven public-path reserve cases at `:64880` keep the old semantic result and mandatory work, then restore through a new ordinary operation. Site 6 is correctly labeled helper-only at `:64955`, because typed Control dispatch excludes that public fast path. The unwind and deliberately incomplete/overflow metadata controls at `:65003` do not claim synthetic journal entries as allocator observations. Required owner/item backing and optional vector backing are distinguished. Payload heap, allocator overhead and RSS remain excluded, as required by the stated scope.

The actual package reserve seams at `crates/oxml-opc/src/package.rs:174`, `:191`, `:1064` and `:1085`, and relationship index/set seams at `crates/oxml-opc/src/relationship.rs:178` and `:769`, retain their real reserve calls and original fallback. Earlier forced-decline controls remain distinct from the new real CapacityOverflow controls at package.rs:4044 and relationship.rs:2039.

## Immutable package and relationship consumers

No normalization, selection, ordering, borrow-lifetime or first-error finding was identified.

`PackageLookup` at `crates/oxml-opc/src/package.rs:92` stores the actual package borrow and both owned-identity/original-key inventories. Sorting at `:111` uses full normalized identity then lexical original key. Lower-bound at `:98` returns the lexical-min alias, without giving exact spelling priority. The fallible normalizer at `:1044` reproduces slash/dot/parent processing and ASCII lowercase, retaining Unicode, percent and backslash bytes. Checked path and segment capacities cover its pushes. Each query-normalization decline calls its matching old getter at `:123`, `:134`, `:142` and `:149`. Returned payload and relationship borrows use the package lifetime, independently of view metadata lifetime.

Word constructs its one view after the actual class gate at `crates/rdocx/src/document.rs:28057`. The sixteen same-package getter replacements preserve main namespace/source proof, styles Arc proof, optional-parser policies and note/comment handling. The separate kept.package getter at `:28408` remains attached to its original owner. Identifiers, Parsed creation and LocalCellSource remain actual work. Explicit drop at `:28434` precedes the package move.

`RelationshipLookup` at `crates/oxml-opc/src/relationship.rs:154` lower-bounds exact IDs sorted with original ordinal, preserving the first vector occurrence, empty IDs, case and numeric-looking distinctions. `allocate_id` at `:739` keeps the actual first vector scan. Only a collision with remaining attempts builds the borrowed set. Decline consumes neither an extra attempt nor a different candidate. Numeric success updates next_id in the original place, and generated fallback retains its original sequence and update policy. Direct public mutation remains possible between immutable phases.

PPT starts the package view after signature/media/main-class gates at `crates/rpptx/src/lib.rs:4130`. One actual presentation relationship view is shared through layouts, master records and slides at `:4193`. Per-master layout filtering at `:21728` stays in vector order. Existing missing/type/external checks, stored malformed-master Result, exact Parsed stored-key/Arc reuse and actual parsers remain authoritative. `required_part` at `:22799` keeps its original MissingPart cause. Outside-phase callers, including HTML, pass None. Views drop at `:4279` before package movement. No view is passed for a different package owner in the inspected call graph.

The other Rust changes are the approved re-export and private helper signature propagation in comparison.rs, revision.rs and html.rs. They do not add an independent semantic policy, Python API, trait, generic parameter, module or feature flag. Existing public mutable maps and vectors remain intact. The concrete doc-hidden public additions match the approved API contract.

## Discriminators, observations and limits

No test-design finding was identified in the reviewed fixtures. Execution availability is reported separately.

The structural cases at `document.rs:63891` and `:64091` compare actual nth pointer order across Table, Row, Cell and Control roots, including nested variants and equal boundaries. Bad nested boundary cases decline the complete view. The selector/writer, late paragraph, correspondence and before/after unrouteable-owner fixtures distinguish error order from successful target selection. The correspondence callback is required to remain uncalled on refusal. These reject jump-to-target, ordinal affiliation and early global-map-error implementations.

The corrected Field fixture at `document.rs:64599` retains the original complex-cell-only source as an eligible no-dispatch case. It adds a separate direct-body complex Field plus the original live cell Field as a genuine complex dispatch case. Actual mandatory-prefix scanning establishes the latch premise. Each independent root retains its own original owner/instruction/cache/source tuple, full model, parts and XML. Independent root IDs are neither normalized nor compared as shared identity. Dispatched cases require the complete old count/work map and no optional traversal. The two-owner eligible case requires only the precise removed second-route scans, while preserving the suffix. Callback, save/reopen and selected text assertions remain. This rejects the failed premise that any live complex Field necessarily dispatches during the mandatory body prefix.

Package fixtures at `package.rs:1706`, `:1773` and `:1808` discriminate authored lexical aliases, empty payloads, matching fallback getters and drop/mutate/rebuild lifetime behavior. Relationship fixtures at `relationship.rs:1094`, `:1152` and `:1239` discriminate first duplicates, direct replacement, constructor/default starts, collision continuation and wrap. Real extra scans at package.rs:1855 and relationship.rs:1195 test named-work sensitivity, rather than incrementing fake counters. PPT's fresh/staged load fixture at `lib.rs:32482` compares order, bytes, retained Arcs and four earlier-error classes against a malformed later slide. These internal comparisons do not establish external native parity.

The actual retained old L3 result is RED only after all six semantic windows, with cold owner/item 124/65, 244/125, 484/245 and warm 122/63, 242/123, 482/243. Its retained classification is in `/private/tmp/s961-f296-old-l-preparation-3/native-old-l-3/CLASSIFICATION.json`.

Actual current attempt 2 records CHECK success, fresh artifacts and all 30 memberships, then ten Native passes. Its W3 stderr records cold 6/6 and warm 4/4 at 60/120/240, with zero legacy typed steps. Case 11 actually failed on the complex-cell dispatch premise. The failure remains at `/private/tmp/s961-f296-current-local-transport-2/attempt-2/case-10.stderr`. The corrected fixture and remaining 20 cases are unexecuted in the supplied state. This review does not turn that failure into a pass. Older OPC, PPT and borrow outcomes retain their original source cohorts and require applicable-source adoption before current-union credit.

A1 has static and the stated bounded physical controls. A2 has the actual named W3 observation only, without an end-to-end linearity, timing or memory claim. A3/A4 have substantive implementations and prepared/current-source controls, while older executed cohorts remain attributed. A5's selected Native controls do not replace installed affected public calls and final held/fresh/reopen qualification.

HLD03/04/10/12 contain exactly the plan's required updates. They describe the qualified mechanism and retain distinctions between named backing charges, actual source authority and final memory/performance acceptance. Their presence is not runtime proof.

## Not found and handback

Correctness: zero findings. Contract: zero source-conformance findings. Panics: zero findings in the added production paths. OOXML: zero findings. Tests: zero source-design findings, with the unavailable outcomes above explicit. Structure: zero findings.

F295 has since integrated canonically, but this worker predates its diagnostic composition. Its actual provider hooks, scoped F296 gate, current continuation, affected installed/borrow/all-feature consumers, original numerical protocols, F286 source/history/memory obligations and final integrated hash/schema/native/typing/WASM/package/risk union remain due. No new F295 budget or whole-feature pass is inferred. Pending composition and final acceptance are not reclassified as a concrete product defect without a cited wrong case.

The review pass ends with this report and returns control to Root. No remediation was performed.
