# F-X289, implementation, pass 1

**Reviewed**: `git -C /Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x289-codex diff` on branch work/f-x289-codex at HEAD 4979305e. Nine files, 2158 insertions and 25 deletions.

| File | +/- | sha256 |
|---|---|---|
| crates/rdocx/src/document.rs | 972/16 | 25fe58411e7bbc7e5b60d4163994a86f77f09efe8a9146f2209d44f60dbbde38 |
| crates/rdocx/src/field.rs | 786/0 | 3b1e02966238ef68bace5b16bbb90fa2c808cc8de80f1217989ceaf7f39df143 |
| crates/rdocx-py/tests/test_core.py | 253/0 | faee3736932d9ddf378d57ba22838ec5942f4a8a9aea9b17b29a91a4735c18e9 |
| docs/hld/03-architecture.md | 33/4 | 2bc72ae027d6f210b9d671be24aae4bbb48e1922f7c9fcd8e22a3e78f4a3d91e |
| docs/hld/04-opc-and-packaging.md | 31/2 | 7bb94c77ea1b7906c543cd4dffd37ef713e01470cc92373a9b76259777d537db |
| docs/hld/08-rendering-spec.md | 13/0 | 5fbc06cac8f279693dd413965cb9a63253a867417af6582ae148a009e24677f2 |
| docs/hld/10-bindings-spec.md | 22/0 | 058b76560eeba7072589912e967ee395df193136e77a9fb3d6585cbfa8a2f5c6 |
| docs/hld/12-testing-strategy.md | 44/1 | 7477bdad5bf315abafa8d3629537d36c47aa3f1981a0a416a8bf109c88751849 |
| docs/hld/14-development-backlog.md | 4/2 | e12363eb668160a6b51a3b98eb731c5fe3eaa9ee3e39b15132f10a6741da16ba |

Contract read in full: `.claude/plans/F-X289-design.md` (sha256 e7d164ff...aeb6e), including A1 to A14, the finite TOC amendment, the Hash harness section and the append-only styles amendment. Adopted packet `/private/tmp/s961-f289-style-append-contract-proposal-1/REPORT.md` (6744c8e0...ab91c) and its contract review pass 1. Receipts `/private/tmp/s961-f289-append-impl-1` (RUNS.json, 02-test-red, 04-test-green, 05 diagnosis note, 08 probe note, FINAL_SHA256.txt whose document.rs and HLD hashes equal the worker files above). Earlier field.rs source preflight passes 1 and 2. Supporting reads: `crates/rdocx-oxml/src/styles.rs` CT_Styles parser and writer, `properties.rs` word_prefixes_at, document.rs StylesPartCache construction sites, rebuild_toc and evaluate_toc in field.rs.

**Reviewer**: claude independent microscope subagent

**Verdict**: 0 defects, 1 smell, 2 nitpicks

## Defects

None.

## Smells

### S1, heading-simple conversion commits even when the inner rebuild declines the converted owner
`crates/rdocx/src/field.rs:3407`

After positive admission the outer call converts the simple owner, reopens and runs `normalized.rebuild_toc()?`, then calls `self.commit_staged_mutation(normalized)` at :3408 unconditionally on any Ok. The inner complex path can return Ok without rebuilding: `if toc_fields.iter().all(Option::is_none)` at :3428 returns a report carrying a KeepStored diagnostic and commits nothing inside. In that case the outer commit publishes the converted document, so the original simple cache text is replaced by an empty complex result while the report carries a diagnostic. That contradicts plan :442 to :444 ("Only a fully successful final candidate is committed", "Retire the simple-retention diagnostic only for the actually rebuilt owner").

Today this branch looks unreachable. Admission (`simple_heading_toc_instruction`, field.rs:9639) accepts only explicit o with a valid range plus argument-free h and z, which `evaluate_toc` maps to `FieldOutcome::TableOfContents`, and lock is false or absent. Safety therefore rests on an implicit coupling between the admission grammar and every KeepStored route in `evaluate_field` (preparation failure, nested association, visibility, lock). A future evaluator refusal would turn into a silent lossy conversion. No control pins it. Guard the outer commit on the inner run actually rebuilding the converted owner, for example no KeepStored diagnostic for it, or record the coupling with a discriminating control.

## Nitpicks

- `crates/rdocx/src/document.rs:3014`, the private `scan` helper carries `probe` and `advance` parameters that exist only to index the cfg(test) observer, and production silences them with a discard binding at :3018. The observer has no production effect, but test bookkeeping shapes a production signature.
- `crates/rdocx-py/tests/test_core.py:19193`, the outside-styles regex `<w:style\b[^>]*>.*?</w:style>` also matches a self-closing `<w:style .../>` and then extends lazily into the next style. On such an input it can only produce a false failure, never a false pass, so it does not weaken the comparator.

## Not found

**correctness, document.rs predicate**: `appended_styles_source_ranges` (document.rs:3003) matches REPORT items 1 to 8. It requires strict growth, generated length equal to authored length, unchanged `doc_defaults` and `extra_xml` in both authored and generated models, and full PartialEq of every old style against both successors. CT_Styles has exactly those three fields (styles.rs:1681), so no model state escapes the comparison. No float fields exist in the style model, so a NaN reread mismatch cannot arise. Both scans require no BOM, valid UTF-8, a UTF-8 or absent declared encoding, no DOCTYPE, one non-empty literal `w:styles` root with `xmlns:w` and `xmlns:r` bound canonically (:3071), sorted decoded root declarations that are equal, no root text, CDATA or entity outside whitespace, direct style counts equal to both model lengths, and no root child after the style run. Length uses `checked_add` against the actual generated length (:3195), and insertion and suffix bounds are rechecked.

**no unproved state on the append path**: model, root, count and order checks all precede `Some`. The scan `?` routes cannot add a public failure on inputs that reached it, because both byte streams already passed `CT_Styles::from_xml`, which tokenizes the whole input with the same quick-xml reader and calls `word_prefixes_at` on every depth-0 and depth-1 element. That call performs the same checked attribute iteration and xmlns value decoding as `apply_namespace_declarations`. The final reread equals `parsed` by construction: original bytes in an identical root binding context reproduce the source model, the copied suffix reproduces the generated tail, and both prefixes were already proven equal. So the postcondition Err at :30974 is defensive and contract-mandated.

**mandatory order**: reservation, numbering, classifier, writer (:30915), root retention, generated parse and feasibility (:30925) all run before the helper in their old order. Moving the generated parse before `set_part` changes only unpublished partial state on a parse error, as the contract allowed. The classifier keeps its emitted-model hit, parsed-model hit with the Unserializable writer retry, and miss read with proof, unchanged apart from the returned tuple.

**final authority and cache**: on Some the final bytes are genuinely parsed, compared, and bound as `self.styles` (:30982) and `cache.parsed`, with `cache.bytes` the installed Arc and `emitted_model` None. On None the old bytes, model and `emitted_model = Some(self.styles)` are unchanged. Every StylesPartCache construction (document.rs:26312, :28756, :30799, :30991) stores a genuine parse of its bytes, so the cache-hit tuple is real source authority. Hit and miss return equal models for the same bytes, so cache presence never changes eligibility or output. A post-flush reopen in rebuild_toc already used the parsed model in the old code, so TOC layout inputs are unchanged.

**panics and copy**: with i <= L, L+S <= G and S > 0, `copy_within(suffix, i)` stays inside G and tolerates overlap. The prefix `[..i]` and tail `[i+S..L+S]` writes come from the distinct immutable source Arc and are disjoint from the moved suffix. Then the buffer truncates to L+S. `generated_styles[old]` and `[new - 1]` are in range because the count equals new and new > old. There is no unchecked arithmetic or untrusted slicing.

**namespace narrowing**: restricting the local `w` refusal to a literal `w:style` element (:3100) is sound. A depth-1 element's namespace depends only on its own declarations and the root's, and the scan resolves it from exactly those. Alias-spelled, default-namespace and locally rescoped direct styles still decline, and a nested `w:styles` declines. A redundant `xmlns:w` on a generated `w:docDefaults`, the case 04-test-green hit, affects neither direct-style identity nor the suffix's inherited scope, which is the root alone and proven equal.

**ooxml schema order**: the CT_Styles sequence ends in `style*`. Insertion follows the last direct style, and any later substantive particle declines. With zero old styles, insertion follows the last pre-style child, matching the writer's docDefaults, extras, styles order. Trailing comments, PIs and whitespace stay after the suffix.

**callers**: `styles_differ_from_part` has one caller (:30907) inside the shared `flush_to_package_in` used by ordinary and template publication. TOC entry styles, add_style, add_common_styles, built-in, reference and merge reach the rule only through that block. Reciprocal-link, rename, default and reorder mutations fail prefix equality. Explicit fragment pruning and `CT_Styles::to_xml` are untouched.

**tests**: three A13 tests failed at literal byte assertions on old code (02-test-red), which is a real semantic RED. The A13 positive checks cache and model pointer identity, `emitted_model` None, FX282 work [2,2], and the F295 row-2 parse count. Those reject a reconstructed model or a skipped final read. It also checks repeat, reopen and a later second append. The cache test rejects any hit-only eligibility. The A14 byte assertions pass on old code by design, but each case is admitted by a naive appender lacking the specific guard (root alias, default-namespace root, alias or rescoped style, late child, root text, BOM, declared encoding, length), so its full-writer byte comparison is discriminating, not only an observer count. The writer-failure and malformed-source controls keep the exact first error and unchanged part and cache, and record zero helper attempts.

**structure**: no new file, module, trait, generic, public API or flag. The observer, thread_local, RAII attempt and Drop are all `#[cfg(test)]`. The two `type_complexity` allows (:30733 and the test mutation table) follow the file's 29 existing commented allows.

**field.rs**: the original clone, prepare, complex scan and diagnostic scan run first. Admission requires exactly one diagnostic and zero complex spans, a direct body paragraph, pPr-then-fldSimple order with exact adjacency, qualified expanded-name duplicate detection with `with_checks(false)`, the finite attribute and measurement grammar including cstheme (earlier D289-I1 closed), and no text, comment or PI outside `w:t`. Fragment helpers run only after positive admission. The generated runs are locally bound, XML-escaped and in schema order. The late-bookmark control matches the exact complex-route cause (earlier D289-I2 closed). Apart from S1, nothing else was found.

**test_core.py**: the helpers are underscore-prefixed, so pytest does not collect them. Imports exist at module top. Outside-owner comparison runs against an independent no-action open and save, per plan A7. The styles comparator removes only new entry styles and then requires literal equality with the old part.

**HLD**: all six declared files carry the intent. Their claims match the code, including the fallback list, zero-old-style insertion, the in-place bound and the conditional seven hash keys. Prose check receipt reports 0 violations, and the added lines contain no semicolon or dash.

## Not completed

- Exact original four through installed Python, Native and CLI after this change. Run 08 was a removed diagnostic probe, so no retained Native test asserts TOC entry-style append bytes.
- Hash harness qualification of the seven conditional styles keys with per-key append witnesses. No harness run is in the receipts.
- F286 omission composition. That code is not in this worker.
- The labelled behavior commit and the final Word, SDK, font, physical and full-union gates.
- This reviewer ran no compiler, test or product code. Recorded outcomes were consumed from the receipts.
