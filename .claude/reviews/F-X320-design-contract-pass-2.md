# F-X320 design contract review, pass 2

Independent review of `F-X320-design.md` draft revision 2, sha256 a692d48c, against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass", `.claude/commands/microscope.md` step 4, `CLAUDE.md` and `.claude/WORKFLOW.md`, and against pass 1 (`F-X320-design-contract-pass-1.md`, sha256 77f62fc0). The reviewer is not the author. Every `plan:N` below is a revision 2 line. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1`. `F286/` is `~/rdocx-temp-custody-20261112/s961-f286-rebuild-1`. Other paths are relative to the canonical root.

## Verdict

Not yet approvable. Two Defects, one Smell, four Nitpicks. Every pass 1 finding is closed, the placement rule is still correct on every route I checked, and the F-X286 list is complete against m17. The whole `regression_test` binary, which plan:265 left "due at claim", fails two tests on the prototype that pass on the predecessor. One is a real output regression: with the strip applied at placement time, saved bytes now depend on the order of story edits, which a tracked invariant forbids. The other is a sixth pinned test the inventory did not find.

## Pin and source verification

- The draft is pinned at e3ffa6c9. The coordinator named 7b318d85 as canonical. `git diff e3ffa6c9 7b318d85` changes no file under `crates/rdocx`, `crates/rdocx-oxml` or `crates/rdocx-py`. `document.rs` 1cea5d93, `comments.rs` 141a8038, `field.rs` 8b1027df, `integration_test.rs` a244bdbd, `regression_test.rs` e0a7a363 and `test_core.py` 9ce8ef44 are equal at both commits and to `DESIGN/logs/r2-base-file-shas.txt`.
- Canonical has since moved again. The local `sprint/s96.1` HEAD is dcb5a909, which adds F-X327 (40103978) and F-X325. Of the files this plan cites, only `crates/rdocx/src/field.rs` moved, to 85c4d0b7: eleven lines inserted at `:3260`. `insert_field` at `field.rs:642` is above it and unchanged. `update_bibliography_caches` moves from `:31267` to `:31278`. `document.rs`, `comments.rs` and both test binaries are unchanged at dcb5a909.
- `docs/hld/14-development-backlog.md` gained F-X331 and F-X332 after line 9556. The F-X320 entry is still at `:9450-9458`. The HLD 04 citations hold: the generic mutation paragraph at `:420-433`, the cross-document sentence at `:2217-2218`, the raw replacement paragraph at `:2525-2530`.
- Prototype hashes match plan:26: `document.f320r2.rs` ba091b3d, `document.f320r2t.rs` d7e096c7, `comments.f320r2.rs` 793ce2d3, `integration_test.f320r2.rs` bcd0c35a, diff `f320r2-proto.diff` 4064f258. The ten mutant files are listed in `DESIGN/logs/r2-f320-mutant-shas.txt`.

## Runs made for this pass

One `git archive 7b318d85` export at `/private/tmp/s961-f320-329-cp2-export` with its own target `/private/tmp/s961-f320-329-cp2-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. Both paths were removed with `rm -r` at 2026-11-13T18:10:54Z. On the base files (`document.rs` 1cea5d93, `comments.rs` 141a8038) and on the prototype (`document.f320r2t.rs` d7e096c7, `comments.f320r2.rs` 793ce2d3), with `DESIGN/probes/probe_f320.rs`, `probe_f320_r2.rs` and `probe_f320_r2_comment.rs` appended as lib test modules:

| Run | Result |
|---|---|
| `fx320_probe_r2_routes`, `fx320_probe_story_editor_declarations` | Every route line equals the recorded `r2-f320-<side>-run3.log` on both trees. Prototype: A2 864 e8f3bc18, A10 929 fd73a691, 958 4cb0311c, 956 fe954ed4, 1757 b090569d, 931 ffcc68f1, 928 e91e150c, 931 6668f1ae, A11 864 42b8cf02, A12 1512 60f7fc85, A13 905 75f97028, 1062 a10ff711, 1768 5b4e6c4d, A14 905 246c566d and 954 0502575b, A15 header 445 17eb6070 keeping only `xmlns:mc`, A16 907 b195efd7, 901 b69a8ae6, 965 3a904caa, A17 1761 041583ea |
| Independent namespace scan (an expat walk of my own, resolving element and attribute prefixes and every token of `mc:Ignorable`, `mc:ProcessContent`, `mc:MustUnderstand` and `Requires`) over all 38 saved parts per tree | Nothing unresolved on either tree. On `DESIGN/logs/r2-f320-parts-mutant-M2-effective-scope` it reports `wp:inline`, `wp:extent`, `wp:docPr` and `r:embed` unresolved, as plan:233 says |
| F-148 Word comment candidate | Base 03ca23e6. Prototype 1189834a. `comments::tests::word_comment_candidate_is_bound_to_recorded_sha` passes on each tree with its own constant |
| Whole `regression_test` binary on the prototype (`document.f320r2t.rs`, `comments.f320r2.rs`) | 2,538 tests: 2,529 passed, 7 ignored, 2 failed, in 1,512 s. Both failures pass on the predecessor and fail on `document.f320r2.rs`, rerun alone on each tree. See D1 and D2 |

The F-X286 checks were by reading `F286/overlay` and `F286/scripts`, no build.

## Pass 1 findings

| Finding | Status | Evidence |
|---|---|---|
| D1 | Closed. A2's input is the predecessor's 1180-byte part, and C4 now has a fixture that tells the rules apart | plan:204, :234, rerun 864 e8f3bc18 against 1166 6c89c81b |
| D2 | Closed. `insert_story_run_staged` and `anchor_story_range` take the placement helper, with legs for all seven public routes and M6, M7 | plan:100-101, :140-141, :214, :236-237 |
| D3 | Closed by identifier, see "F-X286 retirement list against m17" | plan:182-195 |
| S1 | Closed. The scan resolves value prefixes, C5's unreachable case is dropped, M2 is detected | plan:174, :233, :235, my scan |
| S2 | Closed for the insertion class. Every insert route reaches `insert_story_fragment`, which now strips, and two more replacement publishers were found and folded in. A residue of the mechanical search is S1 below | plan:105-116, :133-152 |
| N1 to N5 | Closed | plan:131, :208, :210, :244, :274-275 |
| Q-F320-1 to Q-F320-4 | Adopted as ruled | plan:309-312 |

## Review of the revised approach

- **One strip rule.** `strip_inherited_fragment_declarations` (`f320r2-proto.diff`, the hunk at base `:16419`) records the offset of each depth-0 start or empty tag, then rewrites the tails in reverse with `strip_marker_root_namespace_declarations`, which touches only the first start tag of each tail. Reverse order keeps earlier offsets valid. A removed declaration repeats an in-scope binding, so nothing resolves differently, the argument of pass 1 unchanged. M10 shows the per-element loop is needed.
- **Insertion.** The strip at the top of `insert_story_fragment` uses `story_namespace_scope_at(source, owner.full.start)`, the owner's effective scope, which is what a new child inherits. A self-closing owner is expanded afterwards from the stripped bytes. The only template caller, `template_require_cell_paragraph`, inserts a bare `<w:p/>`, which the strip returns unchanged.
- **Scoped literal replacement.** `replace_scoped_candidate` strips the operation's literal paragraph bytes after the scoped operation has produced them and before the raw splice (`document.rs:52540-52548`). The operation, read and related views are dropped before `set_story_source_xml`, so no scoped source map is left describing the pre-strip bytes.

## F-X286 retirement list against m17

- Every identifier plan:184-189 names is present in m16.1 (`F286/overlay/PRIVATE.rebuild-m16.1-microscope-m15-remediation.patch`, 6e2e777c) and in m17 (`PRIVATE.rebuild-m17-engine-media-registry.patch`, 300d5d92) with the same occurrence counts: `record_p1` 6, `memory_native_f286_p1_checkpoint` 4, `memory_native_f286_p1_pair` 3, `memory_native_f286_p1_saved` 2, `memory_native_f286_retained_p1` 4, `memory_native_f286_assert_retained_p1` 3, `memory_native_f286_p1_control` 3, `memory_native_f286_panic_message` 3, `F286_P1_SCOPE_MUTANT` 6, `F286_P1_EXTRA_DIFFERENCE` 7, the three test functions 1 each, the two observation fields 2 each, `memory_native_capture_cell_package_operands` 2, `PACKAGE_MAP_BEFORE_ORIGINAL_ASSERT` 1.
- m16.1, m16.2 (604d5b80) and m17 each add exactly 68 lines containing `P1` and 61 containing `p1`. m17's EngineMediaRegistry legs add no P1 site, so the list is complete against m17 as well. m18 is in progress (`F286/m18/`) and has no patch yet, so the INT must recheck the list against whichever overlay the retirement revision rebases on.
- The controller at `F286/scripts/f286_controller.py` is now revision 7, d99ae3ad (`F286/M17-RESULTS.md`). Revision 6.1 (c0f6a630), which plan:182 cites at that path, is kept as `f286_controller.rev6.1.py`. Every controller item of plan:188 exists in revision 7: the constants at `:135-144`, the receipt block at `:570-577`, the unexpected-receipt guard over `split-LocalCell` and `comparator-Normal` at `:728-730`, the relabel at `:852-853` and the `retained_p1_exact` summary entry at `:857`. `overlay/BASE.json` is now c488ea25. Nitpick 1 asks for the citations to be updated.
- Q-F320-5. `memory_native_capture_cell_package_operands` entered the overlay at m1, the port, before P1 had a name, but it is gated only on `normal_direct` and writes `PACKAGE_MAP_BEFORE_ORIGINAL_ASSERT`, which no controller or custody script reads (`grep` over `F286/scripts/*.py` finds nothing). Retiring it with its gate (A) is consistent. It remains an F-X286 owner decision, correctly left open.

## Defects

### D1, saved bytes now depend on the order of story edits
`DESIGN/F-X320-design.md:105-116`, `:172`, `crates/rdocx/tests/regression_test.rs:5030-5100` at 7b318d85, failing at `:5099` (`body_and_text_box_assets_do_not_depend_on_operation_order`)

The tracked test adds a picture and a hyperlink to the body story and to a text box story of `f255_story_document`, in both orders, and asserts the two saved packages are byte-equal. It passes on the predecessor and fails on the prototype. I saved both packages from the prototype. Only `word/document.xml` differs, 3,058 bytes forward against 3,211 reversed. When the text box assets go first, the inserted text box paragraph keeps `xmlns:mc` and `xmlns:wp`, because the fixture's root does not bind them at that moment. The later body picture makes the writer's root bind `mc` and `wp`, so in the forward order the same paragraph is stripped of both, while in the reverse order the declarations placed earlier stay, now redundant. The strip is computed against the scope at placement time, and nothing removes a declaration that becomes redundant when a later edit, or the writer's re-rooting on flush, adds the binding to an ancestor. The predecessor kept every declaration in both orders, so it was order-independent. Revise the approach so the placed bytes do not depend on edit order. One option is to strip against the scope the saved part will have, the writer root's canonical bindings included. Another is to strip again when the root gains bindings, in the retained-owner path that HLD 04 already describes at `:2810-2813`. Add this test to the plan as a pinned control with an exact expectation, and add a leg where a related-story insertion precedes a body edit that changes the root.

### D2, a sixth pinned test, and the claim of unchanged outcomes rests on a filtered run
`DESIGN/F-X320-design.md:51`, `:223`, `:265`, `crates/rdocx/tests/regression_test.rs:404856-404935` at 7b318d85 (`fx202_paired_distinct_siblings_three_branches_and_unequal_runs`)

The test cuts the Fallback paragraph out of the saved part after `try_replace_text_at` and parses it alone with `CT_P::from_xml_fragment`. On the predecessor that paragraph carried the redundant `xmlns:w` from the scoped literal replacement, so the cut-out bytes stood alone. On the prototype A11's strip removes it, and the parse fails with `MissingElement("w:p root")` (regression_test.rs:404933 at 7b318d85). It is the same class as A9b: a test that depended on the redundant declaration. The plan lists five pins (plan:51) and states that A19's controls keep their outcomes, but the evidence is the integration binary and a 425-test `regression_test` filter, and plan:265 defers the whole binary to claim. A design that changes output on 17 publishers needs the whole `regression_test` binary on predecessor and fix, as was done for `integration_test`. Add this test to the pins with its updated expectation (close the cut-out paragraph with the part's bindings before parsing, for example), and record the whole-binary outcome.

## Smells

### S1, the mechanical inventory searched two of the three closure helpers
`DESIGN/F-X320-design.md:135`, `:150`, `DESIGN/logs/r2-f320-closure-inventory.tsv`, `crates/rdocx/src/field.rs:9496`, `:31502`, `:31531-31565` (e3ffa6c9 numbering, `:9507`, `:31513` and `:31542-31576` at dcb5a909)

The search covered `close_content_fragment_namespaces`, `serialize_content_fragment` and `insert_story_fragment`. A third helper, `xml_fragment_with_namespaces` (`field.rs:9496`), closes a serialized fragment by adding the given bindings to its first start tag, and 14 call sites publish its output into story parts: bibliography and citation caches, TOC entries (`simple_heading_toc_edit`, `toc_close_fragment_namespaces`), generated field caches (`generated_write_paragraph`, `generated_simple_span`, `generated_simple_cache_xml`, `generated_normalize_simple_tables`) and `bibliography.rs:1256`. The inventory's own row for `update_bibliography_caches` reads `splice publishes`, while plan:150 says it "closes a cache only to parse it, not a splice". Both are partly true: the closure at `:31502` is parse-only, but the citation branch then splices `xml_fragment_with_namespaces(runs, {w})` output into the story (`:31531-31565`), a run whose start tag carries `xmlns:w` inside a parent that already binds `w`. These are field-result publications at run level, not story items, so they may fall outside this story's title, but the plan claims a complete inventory "found mechanically by helper and by behaviour" (plan:303). Give the 14 sites a row with a disposition, excluded as field-result cache publication with that reason, or folded in, and correct plan:150. Under the user's direction a confirmed redundant-declaration output on those routes is a finding to route, not to drop.

## Nitpicks

- `DESIGN/F-X320-design.md:16`, `:182`. Re-pin the F-X286 citations to m17 (300d5d92), `BASE.json` c488ea25 and controller revision 7 (d99ae3ad) with the line numbers above, and name m18 as the overlay to recheck at the retirement revision.
- `DESIGN/F-X320-design.md:26`. Record dcb5a909 and the `field.rs` shift (85c4d0b7, +11 after `:3260`) as the re-pin evidence, or rely on the existing "re-pin by content at claim" with the shift named.
- `DESIGN/F-X320-design.md:212`. A9b says the assertion rules out a nested or adjacent control. `w:sdt><w:sdt>` and `w:sdt><w:sdt ` catch a control directly inside a bare control start tag or directly after a control end. A nested control written inside `<w:sdtContent>` is caught by neither the old nor the new form. Either say "adjacent or doubled start", or add `w:sdtContent><w:sdt` if nesting is the intent.
- `DESIGN/F-X320-design.md:213`, `:296`. The ignored `word_opens_comment_reply_and_resolved_thread_without_repair` asserts the installed bundle equals `WORD_VERSION` and `WORD_BUILD`. The behaviour commit lands before the Word 16.115 session, so state which commit sets those two constants: the behaviour commit changes only the SHA, and the session's evidence commit sets the version and build Word actually reports, as `.claude/plans/F-X279b-design.md:237` prescribes.

## Ruling on A9c and Q-F320-6

Adding the moved candidate to the Word 16.115 session is the right route. `.claude/plans/F-X279b-design.md:237` already prescribes exactly this for any authoring change to the candidate: update the constant only in the labelled behaviour commit with old and new self-hash, never present the self-hash as Word evidence, and obtain a CUA-controlled open of the exact new bytes without repair, with the thread, range and resolved-state observations, on the installed Word. The session (Q-S961-INT-34) already carries native opens for F-X322, F-X327 A7 and F-X329 W1 and W2, so one more export is the cheapest correct place. Option B, keeping the redundant declarations on the comment anchor route only to keep an old hash, would leave a known defect on one route for a pin's sake and is rejected. Four conditions for the INT. First, generate the candidate only from the revision that resolves D1, because a fix that strips against the saved root can move the hash again, so 1189834a is provisional. Second, put that candidate in custody with a `SHA256SUMS` line before the session, as the F-X329 Word fixtures are. Third, set `WORD_VERSION` and `WORD_BUILD` only from the session's observed bundle (Nitpick 4). Fourth, record that a repair observed in the session reopens Q-F320-6 rather than leaving the pin moved. The only other SHA-bound native candidate in the crate, `WORD_CHART_CANDIDATE_SHA256` (`document.rs:76588`), is unaffected: the prototype's full lib run fails only the comment pin (`DESIGN/logs/r2-f320-proto-lib-full.log`).

## Not found

- Placement correctness on every fixed route, with nothing unresolved on 38 parts per tree.
- Test pins. Beyond the five the plan names, my searches found no other SHA-bound native pin reached by the fixed routes.
- Hash harness. `generate_all_samples.rs` reaches no inventoried publisher, and the recorded check matched 49 entries.
- Composition with F-X329. The two prototypes edit disjoint functions of `document.rs`, as plan:178 says.

Verdict: revise
