# F-X291, word emission microscope, pass1

**Reviewed**: full working diff against Base166d863ee6a6a178d483bf3f006063797cc2579d on work/f-x291-codex. Six approved files,771insertions and2deletions. Product changes are confined to comparison.rs, with existing Native/Python/CLI test carriers and HLD03/10/12.

**Verdict**: zero defects, zero smells, zero nitpicks.

This is the actual independent `/microscope F-X291 --working` pass. F291 is in-progress/codex in the worker's sprint records. The candidate was frozen for review. Only this review file was written, with no source/plan fixes, product imports, tests, builds, measurements, network, commit or push. Review source identity and prior actual evidence were inspected read-only. No final acceptance or provider integration is inferred from this review.

## Candidate identity

Evidence root P is `/private/tmp/rdocx-s961-f291-implementation-1`.

- FINAL_BOUNDARY.json SHA256 `c03b5d95402e58c99328305f6e67270b3ee52792891b2e59a54c13d0a82dea3b`.
- Exact actual git working diff and retained FINAL_INCREMENT.patch both SHA256 `b7d50a90d52124eadbfe381c3542c7571b4107fc7a312734a3573c1e09bb328d`.
- Candidate REPORT.md SHA256 `624a1e005df9204f8bfd21f714a2c0ef9dced4713c3160ab90869aa61b1564f4`.
- Independently authenticated all six current file hashes against FINAL_BOUNDARY. comparison.rs is `f5cf4145f3b61714972e722b39c547d98e4f72fb355874928584a62fbb8eafc8`. test_core.py is `0d63526a2059ab24eeca0ce8cc1cccc1ad2dfe3e19b7b070c7c894b7faa1d7b0`. CLI integration.rs is `f5c9357a7e2eaab92c7e67903388f772c4f0d1066eea9ea727201ca0c269ee33`. HLD03/10/12 pins also match the frozen boundary.

Read the approved F291 plan, its original F279b split-run contract242-258, actual implementation/callers and all six file diffs. The canonical F285 R1 adoption does not change F291's Base or grant another writer its test/HLD lease. Worker progress acknowledges that coordination and preserves the actual failed/corrected premises.

## Defects

Zero.

## Smells

Zero.

## Nitpicks

Zero.

## Correctness

No findings. Ordinary grouping receives the actual coalesced_words flag and actual segment vector (`crates/rdocx/src/comparison.rs:14259`). That flag remains false after actual alignment fallback14171 and for leaf capture. The control grouping caller18745 explicitly passes false. The ordinary merge callers14377/14385 pass the corresponding actual original/edited run slices. the control merge callers18801/18809 use their corresponding original/edited slices with false.

`coalesced_granular_alignment:15563` retains action and physical owner-pair identity and, only for compact Word, also requires the same shell segment and eligible adjacent units on each participating side. It adds Equal grouping in that mode without changing false-mode old changed-action grouping. `contiguous_plain_text_units:15632` requires equal actual RPr, actual same owner, no raw source/extra XML, nonignored plain Text with no alternate drawings, exactly one real typed selection per side, same ordinal and nonempty contiguous explicit scalar intervals. It does not equate absent/empty RPr, None/whole-source selectors, equal spelling across physical slots or gapped scalar ranges.

`merge_unit_runs:15868` keeps the old owner/refusal and append/raw-rebase path for ineligible units and false modes. The compact branch unions only the last actual text payload/selection with the new contiguous fragment, reads the original Text flag through the matching source run owner+ordinal, and recomputes preserve_space as source policy OR new whitespace edge. Unicode ranges remain scalar ranges. Content and typed-selection cardinality stay coupled. It does not concatenate across a tab, raw occurrence, typed ordinal or physical owner.

The unchanged word_format_owners split after grouping14269 remains authoritative for ignore_formatting insertion shells. The publisher still correlates actual run references to their SourceMetadata/RunSource (`comparison.rs:14393`,19127). No text/XML-value identity replaces owner or source role. Complete input partition validation still executes before emission14304. Independently compared all ten function-to-next-function spans named in P/UNCHANGED_MECHANISMS.json to Base: align_words_between_shells, grouped_text_alignment, granular_action, attributed_run_units, granular_text, validate_raw_attribution, validate_fragment_partition, publish_run_source, preserve_run_source and source_text_fragment are verbatim equal. No Source/Field reader, alignment tie, acceptance/rejection postcondition or resource guard was removed.

## Contract

No findings. The change matches the approved mechanism and fixed six-file/HLD scope. Default/explicit Run, Character, whole Word fallback, inline-control and paired-leaf publication retain false policy. Equivalent split-run equality, logical-word revision wrappers and protected formatting/marker/field/raw behavior remain separate controls. No new public API, default, flag, input language or output permission is introduced.

Actual Native, installed Python and CLI execute the same one-word input texts through real public routes. Exact A291-2 uses the original indexed bearing-survey factory, byte-open original, authorR and midnight timestamp, with edited input left unflushed before compare. The reporter's0.65s, historical sizes and public run counts are not new thresholds or evidence of speedup. Default/dense/sparse throughput remains F294. Issue446 still needs the F291/F292/F293/F294 union. The proposed local dependency-prefix gate still requires actual scoped verification and Root integration. review alone cannot start F294.

## Panics

No findings. New production indexing uses internally produced aligned unit/segment vectors and actual selections from the unchanged attribution producer. compact false short-circuits segment/eligibility access. The nonempty-index guard precedes indices[1..]. The selected typed-source unwrap/index is dominated by the helper's one-Some-selection proof. scalar unwraps are dominated by explicit Some-range matching and contiguity. The Text unreachable branch is dominated by the same plain-Text predicate. Source run/ordinal access uses get and falls back to the unchanged append path if absent. Source-sensitive bounds and publication checks remain downstream. No unsafe block, new externally supplied index API or new untrusted arithmetic is added.

## OOXML

No findings. Actual typed ordinals and union intervals continue through unchanged source_text_fragment12605 and preserve_run_source12698. These retain the actual source leaf shell, qualified attributes, whitespace rules and raw-child placement. No post-serialization normalizer, raw string join or new element/namespace/child-order producer is introduced. Root-attribute/raw records make a unit ineligible instead of granting merge authority. Existing projection/raw-order controls remain relevant and actually passed. The intentional Word segmentation change is declared in the plan, while visible rendering/hash/pixels are expected unchanged and are not re-recorded by this candidate.

No SDK/native UI or universal Word compatibility claim follows from self-produced fixture success. Relevant final schema/native evidence remains due against the integrated source.

## Tests and actual evidence

No findings. Inspected test inputs/assertions and actual raw logs/JUnit/exit files, not just aggregate counts. No unchanged test was rerun by this review.

- Two canonical8MiB predecessor REDs are bound by P/AUTHENTICATED_RED.json and actual red-final.log. The successful build/test process returned101 with two intended shape failures. First actual shape19runs/22Text/6DeletedText versus4/3/1 occurs after successful public compare, revision text and complete resolution/reopen checks. The second reaches source-derived multi-slot helper content assertions after successful public granularity/resolution and protected-byte controls, then fails old scalar payload shape. The source pin and raw failed assertions are retained. Compile/default-stack/16MiB diagnostics are not credited as these REDs.
- Native source now contains the one-word/exact200 test at30310, protected ordinal/property/tab controls30403 and source space/gap/segment/false-mode/Unicode/empty controls30617. The protected paragraph's unchanged public bytes are not the sole protection proof: actual parsed source runs are scalarized and passed into the changed helper at30503. The source-space test captures a real RunSource from the same actual parsed run30643, checks its pointer identity, source selectors, qualified x:slot and scalar fragment output. It fabricates no LeafPublication domain.
- The gap control rejects same-owner/same-ordinal noncontiguous union. The two-words control rejects OR-ing temporary scalar-space flags. Source preserve=true, new edge whitespace, Unicode and empty/None selections have distinct assertions. Explicit segments split otherwise compatible Equal groups. false mode remains scalar. Distinct repeated Same. values carry separate real typed slots, so value equality cannot pass as source identity.
- Verified eleven unique Native PASS memberships: eight retained cases from focused-green.log plus actual exact200-native.log, protected-final.log and space-control-corrected.log. The earlier focused-green batch itself remains10PASS/1FAIL, with its scoped/raw slice test failure retained. Its failed member is replaced only by its actual corrected receipt, not relabeled. Current all-target/all-feature check and strict Clippy exit0 are retained in FINAL_CANDIDATE_CHECKS.json and raw exit files.
- Verified eighteen unique installed Python PASS memberships by parsing both actual JUnit files. focused-python.junit.xml has18successful nodes, but its earlier supplementary200 node is not A291-2. The current one-word/exact200 nodes are supplied by exact200-final-python.junit.xml2PASS, replacing those two memberships rather than inflating the count to20. Current test_core.py17767 asserts exact indexed paragraph payloads,400revisions,600accepted public runs,800physical XML runs,600ordinary Text and200DeletedText, actual author/date and both complete reopened destinations. The initial wrong public4versus3 premise remains an actual failed receipt. Current fallback control17835 exercises public Text-to-Tab Word fallback and both resolution destinations.
- One actual CLI carrier PASS, integration.rs9089, includes new compact one-word compare, revision-list payloads, accept/reject output and reopened destination/source-input checks. CLI_RESULT.json binds the actual0 and binary hash. No CLI200 timing or broader process coverage is claimed.
- The earlier200thirty/sixty cases are correctly supplementary. Independently read P/issue446-case-1-original-authority.py, SHA20f8d5417ee5f937af792bcfbc3add61ad9ee371f36dc97cdf414260a5913370, and compared the constructor/byte-open/author/date/text literals with the current Native and Python exact200 branches. The original clock is not executed by those functional tests.
- The broad old multi-slot diagnostic's failure mode remains unattributed. Current labelled Run success and Word/Character exact atomic postcondition refusals are recorded as current dispositions, not retroactive attribution or a repaired compatibility claim (`comparison.rs:30557-30612`, worker progress). This does not replace the supported public one-word and source-derived helper proofs.

## Artifact applicability

No findings. The wheel's actual build input remains comparison SHA78f14a205dbb80818b7f4a39402ed5ebb22f5b1c8bebb5643a94e11fe95b741b, not the final whole Rust file hash. Independently compared the retained authenticated-wheel-build-comparison.rs and current file: the entire prefix before the newly added cfg(test) region is byte-identical, SHA64a23b7f1e41d5173d9808f285fce470dd314b3cfcab9414df153d41b94f6051. Every item in the added region is cfg(test). Current Cargo.toml/lock and binding Cargo/pyproject match the actual build pins. Later changes are test/HLD only, not new ordinary product instructions.

Read actual ordinary release/locked/offline build exit0, installation exit0 and recorded isolated import identity. Independently hashed the actual wheel3d1beb42d14079016f70d0ad040d56d3b34a3ac2cc38c33e3ab4fd9ddfc61068, verified all14ZIP members covered by RECORD with13valid hashes and only RECORD self-unhashed, and compared all9Python/stub/typed payloads plus native payload byte-for-byte with their actual isolated installed files. Native hash is e9b7eb91cda76cbd2f32d8348fe67608c4e4d8fe2c805d949b419c5f608b6ae7. The retained import identity points inside that environment. No full-file-build identity was rewritten or inferred. The raw unchanged-source warning is not hidden by a warning-free build claim.

Final format/prose/diff raw exit files are0. adapter-sync0 reuse is limited to unchanged canonical skill/adapter inputs. These prior checks are consumed as receipts, not executed by this review.

## Structure

No findings. One concrete eligibility helper is used by grouping and merge, keeping the same rule in one place. No new trait, generic, wrapper abstraction, module, file, feature, crate or binding implementation is added. Existing test carriers receive the new regressions. All three HLD impact files state current intended compact Word behavior and retain public/default/source and final qualification boundaries.

## Pending final debt

This clean microscope does not complete F291. Actual `/verify --scoped F-X291`, prepared handoff and Root integration/provider checkpoint remain to be recorded under the workflow. Final integrated ordinary artifact and actual source applicability, three fresh alternating released/current exact200 timing/output pairs, final full/risk union and relevant schema/native/installed runtime/typing/WASM/hash/pixel/package/hosted riders remain pending. No baseline rewrite, unchanged favorable timing retry, publication approval, numerical/RSS pass or blanket native parity is supplied here. Issue446 stays open until its complete repair-owner union qualifies.

Review pass ends with this file. The implementing agent owns any subsequent distinct remediation phase. No changes to the candidate are authorized by this report itself.
