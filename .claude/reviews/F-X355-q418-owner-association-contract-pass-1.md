# F355 Q418 owner-association supporting contract review, pass 1

Defects: 0. Smells: 0. Nitpicks: 1.

Disposition: the bounded diagnosis/association direction is coherent, but it is not a source-ready binding protocol. Resolve the receipt-field wording below before selecting instrumentation. I authored the earlier independent runtime review, not this contract or its proposed association.

## Nitpick

### N1. The proposed owner-loop index is not an existing computed local

`.claude/scratch/F-X355-q418-owner-association-contract-20261121/CONTRACT.md:47` includes owner-loop index among ALREADY computed primitive values. The current matcher uses `for owner in owners` with no index/enumeration local (`crates/rdocx/src/document.rs:4849`). Candidate vector lengths and stored ambiguity flags are available at the leaves, but that owner index is not. Omit the field under the stated existing-operands-only restriction, or explicitly describe and select the added observational loop-index bookkeeping. Do not present it as an existing local or derive it through an extra owner search. This does not invalidate the literal leaf-code receipt or the association architecture.

## Authentication and observed boundary

Read HANDOVER first, full CONTRACT/PINS, relevant sole-plan/progress, prior B1 owner-start/residual contracts and actual source. The output was absent and Git-untracked. Manifest `73edda5c5020d8cf90ea6ff59b5bf949846764c88c79d81c4eca050c13c78f07` authenticates all three members. All thirteen pins match actual hashes/lengths, including immutable runtime58718a04 and source39c42290.

Rows0/2/3 remain actual first changed-save failures with no returned changed output C. The unchanged canonical matcher has three exits with the same message, and the runtime does not identify which was reached. The proposal preserves that uncertainty (`CONTRACT.md:7`, `:9` in the packet). Its jc explanation is plausible source reasoning: logical snapshots include qualified child structure, and candidate selection requires exact structure before marker/semantic fallback (`crates/rdocx/src/document.rs:3896`, `:4859`). It is not an observed candidate-vector trace or universal cause.

## Association direction and genuine stops

An output-only namespace tape cannot by itself establish the missing owner correspondence before successful replay/publication. Existing B1 handback also first uses the same legacy selector, then joins its selected range to an actual emitting row. It cannot solve a missing target merely by recording producer rows (`.claude/scratch/F-X355-owner-start-residual-contract-20261121/RESIDUAL-CONTRACT.md:17`). The proposal identifies this circular dependency rather than treating prior component approval as a Q418 repair.

The proposed source/current binding requires two authenticated ends and real lineage, not paraId, pointer liveness, ordinal, semantic equality or matching range alone. It records source part/root/frame custody and actual current BodyContent custody with bounded current metadata (`CONTRACT.md:21` in the new packet). Those are proposed fields, not available facts or API.

Both candidate birth routes retain concrete limitations. The lower parser creates actual returned items at physical roots, but Native lacks the selected authenticated namespace-root handback. Existing open also attempts ordinary serialization and may retain its result, yet that optional proof is converted to None on failure (`crates/rdocx/src/document.rs:30378`). Capturing new rows during that actual emission would not require another writer, but obtaining a qualified source end may still need unselected logical work. The proposal explicitly stops rather than silently scanning again or turning old successful open into a new error (`CONTRACT.md:25`, `:27`).

The COW frontier is real: paragraph_mut enters the model mutation path, and nth_paragraph_in_body locates a borrowed slot before Arc::make_mut (`crates/rdocx/src/document.rs:42547`, `:8382`, `:24037`, `:24058`). The proposed before/after relation must cover actual clone and Weak-only dissociation without retaining another strong old root. Arc staging supplies useful current custody, not the absent original source end. No such handback implementation or public cross-crate API is approved by this note.

Emission association must use the actual current receiver/invocation/frame and successful output range. Duplicate/foreign/reordered/nested/shared roots, moved owners and conflicting requests cannot inherit authority from the first pointer/paraId hit. Newly bound direct roots remain a finite first domain. Legacy caches, expired/unbound associations and unsupported containers retain the old guarded fallback and its ambiguity errors (`CONTRACT.md:33` through `:39`). This is conditional additional correspondence, not a guard skip or permission to discard promised eventual domains.

## Numeric receipt and retained gates

Apart from N1, the proposed diagnostic is appropriately confined to the three actual same-message Err leaves and their reached primitive branch state. A structure comparison would be evaluated once and reused, not repeated. No candidate rescan, fingerprint, parser, getter, raw payload or arbitrary equality is added. Error construction/return and lock/drop order remain mandatory, with inert disabled behavior and best-effort numeric output (`CONTRACT.md:47` through `:51`). This instrumentation is not present or authorized for execution.

Actual leaf distinction alone would not prove binding birth, causal repair or output semantics. New row/capacity/COW/scope/transport work, old admission/sticky/descendant errors and the new protocol's own validation position require separate selection and proof. No new input, Source role, credit, allowance or preparer is supplied. Exact no-extra-scan source-to-model handback remains the immediate stop, and all B1/B2, full A1-A8/V7, cache/Source/resource/API/SemVer/LOCAL/formal/final gates remain open (`CONTRACT.md:41`, `:43`). No source modification or execution occurred in this review.
