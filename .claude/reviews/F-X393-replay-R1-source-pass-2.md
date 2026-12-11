# F393 R1 Q414 changed-source review, pass 2

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: the bounded test-fixture correction is ready for a separate application and ordinary compilation/runtime decision. This review establishes no revised premise pass, intended RED, product repair or provider acceptance. I authored the preceding source and runtime reviews, but neither this correction nor its execution evidence.

## Authentication and preservation

Authenticated all 14 members against manifest `58c79972a0f7c712457c013d4b85e483bbbf67849e7e607d65b6d44a53f8bff4`, all 15 original source members against `8276108f`, and all 18 original runtime members against `b62cdfec`. All 18 authority/source pins match the bytes identified by PINS.json. The revised beforeimage is the exact originally compiled candidate `e2f9e98c5cb454faa44ff50d999185bcae0f7b342c86956e6348474587796da5`. The prospective candidate is `c624366143b48fd71f309ef2f1725d36dd03911ce0d4a97f95721d1b2b615c50`.

Applied both diffs as byte transformations in memory and recovered both complete snapshots exactly. The full-file comparison contains insertions only inside the existing cfg(test) helper. Every original line remains in order, including all 24 original assertions, production and observer hooks, guard/helpers, old tests, replay operations and final zero expectations. The 5567-input and 358-input before rosters equal their original candidate rosters. Each revised roster preserves membership and modes and changes only template.rs length/hash. These are prospective inventories, not installation evidence. See `.claude/scratch/F-X393-q414-R1-fixture-source-revision2-20261121/forward.diff:3`, `PREDECESSOR-BINDING.json:4` and `FACTS.md:31` in that packet.

## Concrete fixture and type applicability

The mutation reaches the actual model before the first save. Native `Document::new` constructs `CT_Document::new`, whose body is `CT_Body::new`. That body starts with empty content and a real default section (`crates/rdocx/src/document.rs:27595`, `crates/rdocx-oxml/src/document.rs:14260`, `crates/rdocx-oxml/src/document.rs:13533`). `DocumentModel::deref_mut` clears opening-clone metadata and applies `Arc::make_mut` to the owned document (`crates/rdocx/src/document.rs:8382`). Thus the new assignment changes the serialized donor, rather than a detached model or returned inventory.

The assignment and absence/empty-content premises precede the unchanged paragraph loop and initial serialization. The actual add-paragraph API pushes an Arc-owned `BodyContent::Paragraph`, so the new `item.as_ref()` match uses the real content type. Returned item kinds are Copy, so matching the borrowed item's `kind` does not move an owned payload (`crates/rdocx/src/document.rs:42412`, `crates/rdocx/src/template.rs:52`). No additional borrow escapes either assertion. See `.claude/scratch/F-X393-q414-R1-fixture-source-revision2-20261121/candidate-template.rs:6110` and `:6157`.

The unchanged exact cardinality assertion still independently requires zero items for count0 and exactly the requested count for count1/8. The added returned-kind assertion requires actual Source(Paragraph) items. It cannot conceal an extra preserved section by filtering the collection. Both disabled and enabled calls still use every original 0/1/8 row, and no operation, Source ingress, allowance or copy producer has been added or removed (`candidate-template.rs:6157`, `:6219` in the same packet).

## Section attribution and evidence limits

The static attribution is supported. `CT_Body::write_marked` emits a present section after its content, including in Frame mode. Native block assembly composes that actual frame tail into the main Source. Scoped inventory consumes the current Source, admits PreservedNode items and constructs their real `TemplateItemKind::Source(item.kind)` entries. The qualified direct-item classifier maps sectPr through the PreservedNode branch (`crates/rdocx-oxml/src/document.rs:14093`, `crates/rdocx/src/document.rs:11846`, `:53674`, `:19611`, `:19699`, `:20096`). Removing the model section before serialization addresses this fixture source without changing that classifier.

The old raw runtime establishes donor Ok(5739), successful operation/inventory construction, and cardinality 1 versus 0 only. It does not print an item kind or XML (`.claude/scratch/F-X393-replay-R1-run-20261121/body.stderr:31`, `:43`, `:45`). The revised packet explicitly preserves this distinction and leaves parse, evaluation, replay, observation and intended final RED unproved (`.claude/scratch/F-X393-q414-R1-fixture-source-revision2-20261121/FACTS.md:9`, `:35`). No new compilation or body was executed during this review. Q414's original failure remains preserved. R2-R6, fixed/mutant qualification, scoped/final gates and F362 composition remain separate.
