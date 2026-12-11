# F-X391 baseline source pass 2

Defects: 0. Smells: 0. Nitpicks: 0. Q1242 closes at source level. Compiler, actual baseline input admission and runtime outcomes remain unqualified.

Read the source2 HANDOVER first and consumed source1 pass1 outside the affected correction. Independently authenticated all eleven payload sizes/hashes in manifest `9a262e6cc7cd02f1c4d949924395549b844fefb6f3cb159ec4af30a64942f489`. Fixed comparison.rs is `ba5f938acc661ffc95ce6a82b90a99c08d387cfde3eb989c56135d270f8b3c27`. The actual before/after diff adds the destination helper and replaces the part-wide substring predicate/observation only. Fixture construction, unsafe test, primary case roster, all other assertions, production and preexisting tests remain unchanged.

The helper at `crates/rdocx/src/comparison.rs:31613` obtains the actual normal owner by requested id, then binds its physical span to an actual qualified Word footnote element in the complete part XmlTree. Text and markers are collected only inside that owner span and only from qualified Word nodes. Another owner/special's substring or a foreign same-local node cannot satisfy the corrected oracle. Text nodes with element children fail rather than providing partial text. Character references are decoded before independently expected comparison.

The helper requires a single direct qualified Word paragraph with one direct pPr/pStyle carrying actual Word val FootnoteText. Exactly one qualified footnoteRef is counted. Its actual parent must be a real Word run directly under that paragraph, with one direct rPr/rStyle carrying actual Word val FootnoteReference. Duplicate structural property/style nodes fail the singleton checks. Prefix spellings are not used as namespace authority. No first text-run index or two-text-run serialization packing is required.

At `comparison.rs:31835`, retaining success now requires the actual owner-local text to equal exactly one leading space plus F391 note literal, exactly one marker and both actual styles. Removing choice still requires owner absence. The independent expected retained/reference choice, physical count3/2, pending zero, exact special spans, root/body sentinels, incoming part, save/reopen and refusal atomicity remain deciding. Actual owner facts are retained in the per-case observation.

The same finite five-command request remains: fresh LIB, two exact positive catalogues and two selected bodies. Its separate actual guard/artifact qualification must precede interpretation of results. No future API, model forcing, Source permission or Native credit is added. The constructed Root-shaped fixture remains distinct from original contributor identity and new Word execution.

No broader contract or unchanged product confirmation pass occurred. Only this report was written, without source, plan, scratch, Git, compiler, target or runtime changes.
