# F-X299 allocator, address and commit contract, pass 1

Preparation author: scope_successor_design_review. Independent reviewer: cell_picture_review.

Reviewed the new 149-line REPORT, CONTRACT_DELTA, HANDOFF and their source/custody inputs at `/private/tmp/s961-f299-allocator-address-commit-closure-1`. All seven declared members authenticated. Manifest SHA256 `2d77d5a601861f00b3aeaa6d226b7233896edf2cccc69f7a927111d0e4a0299e`. REPORT SHA256 `10bb77febfde991c750b260be0cff45b2dc07b1cd59cb674fc99ab1dc1fe3c0c`. SOURCE_PINS SHA256 `25512f970cd71530e4a2106e98077f58fd168bc6c4b8e578ff332eab53b084cc`.

Verdict: 0 defects, 0 smells, 0 nitpicks in the new bounded C/B contract. No whole-F299 approval, implementation, A6 pass or provider completion follows.

## Defects

Zero.

## Smells

Zero.

## Nitpicks

Zero.

## New contract assessed

### Operation-local import maximum

The proposed scalar has an exact current caller and lifetime. `crates/rpptx/src/lib.rs:10606` is the sole production SlideImportContext construction. The other copy callers at `:10293` and `:10915` pass None. The existing context type is private at `:18990`. Candidate REPORT `:67` to `:71` keeps the original checked addition at copy's actual ID-selection point, changes only which already-current maximum supplies it, and updates the local scalar only from the actual successfully inserted record.

The induction matches current source. Before the copy loop, existing notes-master, font and classic-comment preparation has completed at `crates/rpptx/src/lib.rs:10580`. Inside the loop, `adopt_source_layout` at `:11225` changes layout/master/package state, and `adopt_source_master` changes slide_master_ids, without changing root slide_ids. Copy's actual slide_ids insertion at `:11211` and paired record insertion precede its returned index at `:11222`. A later iteration therefore sees exactly the prior successful maximum plus one. No fallible ID arithmetic is hoisted ahead of earlier source/layout failures. No new retained scalar survives the transaction, failed candidate, clone or reopen.

Empty selection, duplicate requested source indexes, invalid destination/layout and source preflight retain their existing earlier boundaries at `crates/rpptx/src/lib.rs:10387` to `:10508`. Current-max reconsideration after removing the highest slide, max/exhaustion and second-copy failure controls in candidate REPORT `:75` and `:129` distinguish this mechanism from retained high-water state, length-derived IDs, batch pre-rejection or prefix publication. Those controls remain proposed and unexecuted. The work formula at REPORT `:77` describes only actual maximum visits, with no binding-visible counter or total call-cost claim.

### Distinct names and existing addresses

The candidate deliberately leaves all part allocators on their current authority and schedule. MediaNamer's case-insensitive directory/stem matching, extension handling and checked wrap are at `crates/oxml-media/src/lib.rs:16`, `:40` and `:65`. The separate chart policy at `crates/rpptx/src/lib.rs:15082` and `:15366` is not collapsed into that policy. Bulk import's current single name allocator and source-order preselection remain at `:10457`, before staging. Recursive destination naming stays on actual current package keys at `:20506`. No new persistent name index therefore needs fabricated invalidation coverage.

The existing public ordinal and binding generation contracts remain actual. Native unchanged_slides_since at `crates/rpptx/src/lib.rs:6189` is a record-sharing observation. It is not graph or stale-owner authority. The binding additionally requires current membership/generation at `crates/rpptx-py/src/presentation.rs:3424`, actual physical and multiplicity checks at `:3502`, ordinal survival proofs at `:2581` and complete carried-part qualifications at `:3830`. Candidate REPORT `:85` to `:98` preserves those distinct producers and their full-walk fallback. It supplies no new stable-ID public API or handle resurrection guarantee.

### B keeps the complete current acceptance path

Candidate REPORT `:100` to `:120` explicitly selects the old complete pipeline, rather than asserting an unimplemented changed-graph certificate. Actual commit_owned_parts at `crates/rpptx/src/lib.rs:8109` retains forced checked-XML source and signature handling. commit_candidate at `:9920` keeps staging, signature persistence, reopen and delayed assignment. reopen at `:8145` retains the real missing-Parsed ZIP branch and current qualified reread branch. checked_commit at `:8167` retains its independent debug ZIP reference.

OpcPackage::reread at `crates/oxml-opc/src/package.rs:337` still applies baseline/role/size qualification, graph validation, ordered current metadata writing, retyping/character checks and real metadata readback. Keeping these paths makes their current full scans and first-error ordering part of the candidate. No new touched-owner asymptotic claim follows from shared package metadata or a call-local maximum.

The relationship-uniqueness leaf is prior independently reviewed scope. Its retained packets and reviews authenticated, but this review gives it no new independent credit. The same applies to the original private-owner/master proposals, including the package contract authored by this reviewer. Current validate_graph still performs the old check at `crates/oxml-opc/src/package.rs:763`. The candidate names that separate proposed leaf without pretending it is already implemented.

### Controls, structure and first-error boundaries

Candidate REPORT `:122` to `:143` requires actual old-path comparison on a separate genuine candidate, complete saved/relationship/notes/comment/Field state, semantic success before work assertions, exact late refusal and unchanged originals. Proposed new names are correctly labelled future carriers, not actual collection membership. Native cfg(test) visibility is not claimed for Python. The scalar fits an existing private concrete context and needs no new public method, trait, module, cache family, epoch or dependency. Keeping complete graph/address behavior avoids a new Source or Field substitute.

No additional correctness, contract, panic/arithmetic, XML/namespace, test-discriminator or structure finding was found in this new source contract. This is not a claim over nonexistent implementation or actual runtime outcomes.

## Current applicability and retained blockers

All 42 non-F295 source pins remain exact, including current product and canonical F299 contract. The author's recorded F295 seal drift is preserved. F295 changed again before this review: current `.claude/plans/F-X295-design.md` is 32,569 bytes, SHA256 `dfcc80beb4418657b143cda62033bf765c065ab3dd98df8e0b9bbf9d8082d2d6`. Its original 23,644-byte prefix no longer matches. Thus this review does not repeat the packet's historical final-seal assertion as a current 43-file identity claim.

The actual current F295 primitive/LOCAL contract at `.claude/plans/F-X295-design.md:325` to `:384` retains original local predicates, genuine clone/parser/writer activation and final full catalogue/timing debt. It does not observe or automatically instrument this new maximum unit. This metadata applicability difference supplies no product finding, current producer result or completed dependency.

The candidate explicitly leaves A6's whole-call/touched-owner budgets unproved at REPORT `:11`, `:120` and `:143`. Full fallback is a safe acceptance selection, not proof of the stronger performance criterion. F295 provider, implementation review, exact functional/held/refusal/reopen/Field/source controls, all final hash/schema/SDK/native/corpus/typing/WASM/package and ordinary timing/RSS protocols remain pending. F286's 302-byte LocalCell and 28-fingerprint failures, mandatory comparisons, history and memory obligations remain unchanged.

No product import, parser, serialization, fixture, prototype, compiler, controller, test, native action or measurement was executed. Only this private review file was written. Review pass ended.
