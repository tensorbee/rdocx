# F405 Q1782 foreign-word owner setup causal review, pass 1

Result: **1 test setup defect, 0 established production defects, 0 smells, 0 nitpicks**. Reuse Q1782. No owner-control GREEN or semantic product RED is established.

## Evidence binding

Authenticated all ten members of `.claude/scratch/F-X405-Source20-lower-foreign-owner-GREEN-20261201/MANIFEST.json`, SHA-256 `ebf5025aae3d723484a7964522c419bcb976a5168b8514654a17d6f346a8302e`. The directory name is prospective. Actual stdout reports one failed test, zero passed and zero ignored. Actual stderr identifies the first setup assertion at lower document.rs17044. The outer wait receipt records completed chunk035714, exit101 and released lane. This is an actual setup failure, not successful qualification.

The lower document image in the Source20 checkpoint and the retained text image in the Source18 checkpoint both hash exactly to Source20's source map. Read only those frozen implementation images for causality. Current moving Native document, Field and progress were excluded. Source20's prior static assessment remains historical and is not substituted for this actual failed assertion.

## Q1782: declaration-only input does not produce the required retained root record

The fixture at `.claude/scratch/F-X405-implementation-checkpoint20-20261201/after/crates/rdocx-oxml/src/document.rs:17039` puts only namespace declarations on q:p. Its nested q:r/q:t provide text but no paragraph root attribute. Actual parsing succeeds and yields a typed Paragraph. The next assertion at line 17044 nevertheless assumes that a root record retained the foreign w declaration.

That assumption contradicts the actual capture algorithm:

- The document reader passes the actual paragraph root and resolved Word aliases to CT_P at Source20 `after/crates/rdocx-oxml/src/document.rs:15818`.
- Frozen text `RootAttributePlan::read` at `.claude/scratch/F-X405-implementation-checkpoint18-20261201/after/crates/rdocx-oxml/src/text.rs:1087` selects `retain_declarations=false`. The namespace-declaration branch at line 1108 deliberately skips declarations rather than retaining them for their own sake. With no non-declaration root attributes, both the attribute and retained-declaration collections remain empty.
- `emit_in` at that text image's line 1181 returns None for that empty record. Paragraph completion at line 23452 calls `retain_foreign_word_alias_declaration` and appends the root record only when capture returned Some. The alias helper therefore cannot independently manufacture a record for this declaration-only fixture.
- The predicate at Source20 `after/crates/rdocx-oxml/src/document.rs:16153` searches only actual root-attribute records in paragraph.extra_xml. It returns true only if one contains a foreign w declaration. There is no such record here.

This source chain explains the exact observed false predicate without assuming failed parsing, lost source ownership, a producer refusal or an emitter regression. The intended exceptional item writer at Source20 lower document.rs16775 is specifically for a paragraph that actually retains a root-local foreign binding. Declaration presence in the original XML alone does not meet its model predicate. Changing the parser or loosening the predicate to make this input qualify would change production behavior rather than repair this control's unsupported premise.

## Minimum source-backed correction boundary

Retain the same document, Word alias q, foreign w binding, plain kept run, all expected owner/error/refusal assertions and actual one-operation paths. Add a genuine opaque paragraph-root attribute using the foreign w namespace, such as `w:keep="yes"`, to the existing q:p input. This is a recommended future test correction, not an applied fixture or a passed result.

The reason is structural rather than learned from output. RootAttributePlan records an ordinary attribute and its used prefix at frozen text.rs1117-1147. Record emission writes the actual used-prefix declaration at lines 1220-1233. The real foreign w declaration is then present, and the existing helper at line 1278 adds the actual Word alias declaration before the record is installed. An unrelated x-prefixed attribute alone would not establish that foreign w is retained. Existing tests at text.rs41316 use the same root-attribute capture with an explicit foreign w binding and require its retention. Existing root-attribute tests at line 41342 also exercise actual opaque root attributes. No new grammar, getter, root-record injection, Source grant or numerical allowance is needed.

The corrected control must still assert typed Paragraph, actual retained foreign binding and expected text before ownership work, then run the unchanged ordinary acquisition/completion, inherited no-acquisition, clear output-error parity, real finite frame refusal, no-output/sticky and fresh independent None tails. Constructor and writer success remain to be qualified. Do not skip the predicate, weaken it to accept false, return early or count this setup failure as an OLD sensitivity kill.

## Limits and disposition

The actual failure occurs before the first ordinary item emission. It supplies no evidence about ordinary owner acquisition/finalization, inherited output equality, writer-error priority, namespace depletion, sticky refusal, absent output or the final healthy independent operation. None of those tails passed in this run.

Defects: **1**, confined to the new test fixture's branch premise under Q1782. Additional established production defects: **0**. Smells: **0**. Nitpicks: **0**. The recommended bounded fixture repair requires separate authorization and actual rerun. This review made no source change, executed no test and ends at this report.
