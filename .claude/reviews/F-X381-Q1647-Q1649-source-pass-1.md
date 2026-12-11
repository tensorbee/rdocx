# F-X381 Q1647 to Q1649 affected source pass1

Defects:1. Smells:0. Nitpicks:0.

This independently assesses f407's three changed test-material corrections only. I authored earlier Source4 compiler borrows, not this Source6 change. Prior unchanged assessments retain their own scope and qualifications. This is not a full implementation review or execution gate.

Authenticated all20 source payloads, manifest2b9347b95f2ca82b94afe0f30faae6d4874186ccf8f82e28292156abffc427ab, handover21c3559168c522ce3494da94d08eefba4dac5c77b7a97581d318009a2aef86a9, full before/after and both diffs. All7415 current after-map hashes match. Only document.rs and template.rs change. All shipping functions, old Native51/28/Python8 fixtures, classic f378 namespace helper and three previously passing standalone bodies remain exact. Root399ff6 and historical worker1673 remain distinct.

## D1, new test equality requires an unavailable Debug implementation

Worker `crates/rdocx/src/template.rs:6274-6277` adds assert_eq on terminal.kind and TemplateItemKind::Source(PreservedNode). TemplateItemKind at `crates/rdocx/src/template.rs:52-56` derives Clone, Copy, PartialEq and Eq, with no Debug implementation. assert_eq requires Debug for its failure formatting, so the test target cannot compile. Retain the exact equality operand using assert!(terminal.kind == the same value, useful fixed message). Do not add a shipping Debug implementation merely for this test. No compiler was run in this review.

## Changed-material assessment

Q1647's f381_rows at document.rs61801-61896 now uses actual Event::Empty rather than probing source bytes to classify event shape. Its start/end slices use the same explicit leading UTF8BOM displacement, including the nonempty-row closing path. Qualified direct-root rows retain their expanded attribute map and exact physical slice. New source3-row and host2-or0 premises at63744-63752 and63808-63816 precede the unchanged public import. The ten original BOM/container inputs and expected maps/counts remain fixed. This corrects the oracle's coordinate/event premise, without making the importer teach it an expected value.

Q1648 adds a substantive test-only namespace census at61760-61800 with independent element URI/local and attribute URI/local predicates. Existing CID/CEX and foreign rootLink queries now supply their actual namespaces. Alias, foreign-attribute, unrelated Word-element and BOM positives at63964-63991 reject a local-name-only or namespace-blind oracle. Source rRoot premises at64036-64062 independently establish both real modern roots and foreign/opaque child references. Existing root/child/MC/QName, alias/shadow, resource/relationship graph and refusal assertions stay unchanged. Classic f378_attributes remains untouched. No parser or namespace policy changes.

Q1649 changes only the existing cfg(test) repeated helper. At6264-6290 it canonicalizes the actual current root, retains its actual terminal preserved node and Word scope, and inserts before the retained final section rather than after it. At6321-6343 it refreshes current_root through the real template_programs_scoped operation/source factory after publication, so the second canonical correspondence uses the genuinely grown item roster. Original selected item/source stay frozen. Both actual import/insertion iterations, Source/Bytes modes, current-related-versus-original checks and fixed final identities remain. It does not clamp a production range, replace either operation, inject a Source/cache, alter a fixture or implement F407 retirement. The terminal type assertion has D1 above, while the actual frame/lifetime/ordering construction shows no separate material defect.

Authenticated all170 Source5 execution payloads under0a1c535e914ad93d20f1c545c40f8f7e89e9f32a9309e2ec46a780defc8eb549. That source's CHECK/LIB/catalogues passed, three standalone bodies passed and three failed at their actual oracle/helper frontiers. Original51 interim remained unvisited. These observations remain their own epoch, not Source6 passes or a new product cause.

No source/progress, compiler, formatter, catalogue/body, target, probe or non-review write occurred. After D1 remediation and different affected closure, new premises and all affected full bodies/partner tails still need actual Root-granted qualification. Coupled F407/T/S, installed8, work/resource, sensitivities, HLD/scoped/full working/LOCAL and all final riders remain due.

END
