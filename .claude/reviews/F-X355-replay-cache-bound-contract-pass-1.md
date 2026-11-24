# F-X355 replay/cache bound contract review, pass 1

Result: **0 defects, 0 smells, 0 nitpicks**.

Independent review of the field_text_review-authored replay/cache bound proposal. My earlier recommendations and typed-emitter proposal are excluded from independent attestation. This pass checks the new snapshot/marker/candidate occurrence formulas and concrete cache clone/lifetime distinctions. No source, proposal, plan, compiler, runtime or Git action was performed.

## Authenticated scope

Reviewed `.claude/scratch/F-X355-current-design-20261120/REPLAY-CACHE-BOUND-PROPOSAL.md`, SHA-256 `1a16a85bf92b6155764e0f3566cda288a310754f24ae4eb7b493eb150924d596`. All four canonical product pins match the inspected source: Native document6ba15d67, lower document3863ab1f, text77b779b1 and Ruby5b8e46db. The proposal expressly distinguishes canonical paragraph-owned Ruby from the separate private F358 model. Evidence: proposal line 5.

## Snapshot, marker and candidate formulas

The start-string constants are correct. `start:` plus `:[` and `]` contributes9 bytes. Attribute-name joins contribute Q+J, while semantic joins add one equals byte per attribute and the actual decoded values. Empty events create an additional end entry in both vectors. Explicit ends and retained payload events follow the stated string forms. Thus the proposed K and two K-element String arrays match successful production, without assuming decoded/escaped payload equals encoded input. Evidence: `crates/rdocx/src/document.rs:3869` and `:3896` through line4004, and proposal's snapshot section beginning at line19.

Snapshot scope frames are genuinely deep copies: initial inherited/prospective declarations, each Start/Empty parent clone and explicit End's resolution clone. Attribute names are cloned into one vector while separately formatted into semantic values, then joined into the retained start strings. Accounting those transient arrays, strings, joins and active frame chain separately is warranted. The note does not confuse total clone work with live-chain peak or claim a completed decoder allocation bound. Evidence: `crates/rdocx/src/document.rs:3905`, `:3921`, `:3946`, `:3952` and `:3963`.

Marker normalization only removes declaration ranges or copies unchanged bytes. Its drawing-specific qualification can add at most the two namespace facts for a/pic per invocation, but not larger raw output. Markers can contain overlapping subtrees, so the occurrence sum of retained extents is necessary. Direct-drawing qualification also creates transient normalization even when it does not become a returned marker. Evidence: `crates/rdocx/src/document.rs:4008`, `:4048`, `:4115`, `:4174`, `:4259` and `:4352`. element_declared_prefixes selects unique actual element/attribute prefixes from owner declarations, supporting the fact-count envelope at `:3803`.

The filtering and matching collections are real allocations. candidate_namespace_owner_markers constructs all generated markers before filtering, with expected-sized flags, while marker_multiset_matches has actual-sized flags after its length test. Not assuming an in-place collect optimization or exact Vec<bool> representation is appropriate. Evidence: `crates/rdocx/src/document.rs:4459` and `:4484`.

The per-owner candidate bound K_o<=S_l follows the actual replay loop. Candidates own their snapshots/markers and borrow spans. Namespace and conditional semantic candidate vectors borrow those candidates, while targets retain borrowed owners. Stored candidates are released after each owner iteration, so maximum per-owner retained payload and summed repeated work are distinct. The three alternate-owner scans during initial owner construction each inspect at most S_l-1 other same-local spans. Their errors can intentionally become ambiguity flags. Evidence: `crates/rdocx/src/document.rs:4517`, `:4544`, `:4568`, `:4592` and `:4829` through line4964. The proposal preserves that error boundary rather than granting a new fallible prescan.

## Actual model and cache clone ownership

A newly written block really constructs Arc::new(BodyContent::clone(item)), including the paragraph box and its owned descendants. CT_P and CT_R enumerate the cited fields, with canonical Ruby annotation runs/raw vectors while base runs remain paragraph ranges. Evidence: `crates/rdocx/src/document.rs:11759`, `crates/rdocx-oxml/src/document.rs:10167`, `crates/rdocx-oxml/src/text.rs:9711`, `:17301`, `:17327` and `crates/rdocx-oxml/src/ruby.rs:386`.

Field's custom Clone uses an iterative pending/completed frontier and split child arrays. It copies actual owned instruction/cache alternatives by occurrence. Field.source, span and ordered-result paragraph/normalized XML stay Arc-shared, while ordered normalized_cache remains owned. The recurrence correctly includes temporary child/frontier storage and does not infer sharing from equal cache text. Ordinary Clone creates no new receipt. Evidence: `crates/rdocx-oxml/src/text.rs:2120`, `:2261`, `:2285`, `:2369` and proposal's final-model-cache section.

Fresh-context behavior is accurately separated. The ordinary helper copies bytes, the scoped branch uses actual reserved transport, and fresh_context_piece_from clones owners/items plus each StoryItemSpan complex_ancestors vector. staged and initialized standalone_value share their Arc payloads. New proof locks are empty. record.part is a separate full-part copy, not another CT_P clone. Evidence: `crates/rdocx/src/document.rs:9701`, `:9758`, `:10501`, `:10505`, `:11899` and `:31622`.

## Remaining proof and disposition

The proposed recurrences bound logical payload, occurrence counts and requested sizes. They do not certify actual capacity, allocator size, decoder/unescape temporaries, complete model-leaf traversal or enforceable preallocation placement. Those gaps remain explicitly stated. Native cannot inspect Field-private cache alternatives merely because its public Clone can copy them. No extra public accessor, quota, Source authority or claimed lower-private proof is smuggled through that obstacle.

Existing push/format/decode allocation and ambiguity/error handling mean an eager fallible bound walk can change observable order. The proposal expressly returns such a case for disposition. Borrowed assembly, deferred-cache equivalence, typed-emitter coverage, same-work funding and actual root association also remain unproved. These are acknowledged gates, not manufactured findings for unperformed work.

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

Accept the new replay/cache formulas and ownership distinctions as factual design input only. No source readiness, API approval, new Source/allowance, B1/B2 closure or runtime/resource acceptance follows. The next contract work must close actual leaf/capacity/decoder and error-preserving placement gaps before source selection.
