# F-X320 design contract review, pass 1

Independent review of `F-X320-design.md` draft revision 1, sha256 693631b1cee932d222a29564a71b6c1c8f16b2aea64dd6b7ef80bfca696d3e68, against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass", `.claude/commands/microscope.md` step 4, `CLAUDE.md` and `.claude/WORKFLOW.md`. The reviewer is not the author. Every `plan:N` below is a line of that revision. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1`. `F286/` is `~/rdocx-temp-custody-20261112/s961-f286-rebuild-1`. Other paths are relative to the canonical root.

## Verdict

Not yet approvable. Three Defects, two Smells, five Nitpicks. The cause is right and the placement rule is correct for every input I could construct, including rebound prefixes, an item that already carries redundant declarations, a paragraph with its own `mc:Ignorable`, and the paired text box. What fails is closure. The re-edit criterion does not exercise the case it claims, behaviourally identical replacement publishers outside `replace_story_content` keep writing the same four declarations, and the F-X286 retirement list is neither complete nor pinned to the current overlay and controller.

## Pin and source verification

- Canonical `sprint/s96.1` HEAD is 5966c8a2 with a clean tree. `git diff --stat 8af7366b 5966c8a2` touches only `docs/hld/14-development-backlog.md`, `docs/sprints/BACKLOG.md`, `docs/sprints/CURRENT_SPRINT.md` and `docs/sprints/SPRINT_PLAN.md`, the F-X330 registration. `crates/rdocx/src/document.rs` is 1cea5d93 at both commits, equal to `DESIGN/proto/document.base.rs` and `DESIGN/logs/base-file-shas.txt`. The pin at plan:9 holds at 5966c8a2.
- `DESIGN/proto/document.f320.rs` is 6895873d and `DESIGN/proto/f320-proto.diff` is exactly its diff from the base, as plan:9 says. The four mutant files match `DESIGN/logs/f320-mutant-shas.txt`.
- Source anchors checked at 5966c8a2: `story_namespace_scope_at` `document.rs:15415`, `strip_marker_root_namespace_declarations` `:4152`, `close_content_fragment_namespaces` `:16375`, `serialize_content_fragment` `:16443`, `replace_story_content` `:37728` with both splice sites at `:37779-37794`, `edit_story_paragraph` `:39889`, `edit_story_table` `:38917`, `delete_story_table_column` `:42364`, `clone_story_table_row` `:42382`, `remove_story_table_row` `:42415`, `append_internal_hyperlink_staged` `:36569`, the two pinned Rust tests at `:58192` and `:59992`, the Python pin at `crates/rdocx-py/tests/test_core.py:25463`, and the HLD 04 citations at `:420-433`, `:2520-2523` and `:2810-2813`.
- Recorded logs agree with the plan's numbers. `f320-base-run3.log` and `f320-proto-run3.log` give every byte count and hash in plan:19-28 and A1 to A6. M1 to M4 are RED on exactly the legs plan:225 names. `f320-proto-lib-full.log:1520` reports 1213 passed and the two pinned failures.

## Runs made for this pass

One `git archive 5966c8a2` export at `/private/tmp/s961-f320-329-cp1-export`, target `/private/tmp/s961-f320-329-cp1-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. A probe module was appended to `document.rs` as a lib test, run on the base file (1cea5d93) and on `document.f320.rs` (6895873d). Both paths were removed with `rm -r` at 2026-11-13T15:17:30Z.

| Leg | Predecessor | Prototype |
|---|---|---|
| `NsReader` pass over `DESIGN/logs/f320-parts-*` (element and attribute prefixes, and every prefix named in `mc:Ignorable` or `Requires`) | base parts clean | proto parts clean. M2 header part: `element wp` three times and `attribute r` unresolved |
| P1 with the predecessor's 1180-byte story part (d63e1705) as input, cell edited to `F286 again` | 1166, 6c89c81b, `<w:p xmlns` once | 864, e8f3bc18, no declaration below the root |
| `insert_field` at run 1 of P1 cell (0,0,0,0) | 1231, 5cd55c23, `<w:p xmlns` once | identical |
| `add_story_bookmark` over run 0 of the same cell | 1233, 0751ec5b, `<w:p xmlns` once | identical |
| `create_footnote_at` run 1 of the same cell | 1260, 4571c668, `<w:p xmlns` once | identical |
| `add_story_comment` over run 0 | 965, 3a904caa, none | identical |
| `insert_content` at the end of the P1 cell story | 1207, da61e6bb, `<w:p xmlns` once | identical |
| Issue 437 scenario with the A8 expectation | checked part lacks `<w:p><q:extension`, parts differ | both contain `<w:p><q:extension`, byte-equal, 764 bytes |
| Cell paragraph declaring `w14` with `mc:Ignorable="w14"` and `w14:paraId` | paragraph keeps 5 declarations | paragraph keeps none, `mc:Ignorable` and `w14:paraId` resolve through the root, every prefix resolves |
| `w:tc` rebinding `r` to `urn:f320:other`, or redeclaring `w` | the writer drops the `w:tc` declaration on save, paragraph keeps 4 | paragraph keeps none |
| Default-namespace main part, unprefixed elements, cell edit | refused: "cannot serialize a modified document with a shadowed `default` namespace" | same refusal |

## Namespace scope analysis

The rule at plan:86-108 closes the replacement with the item's own scope, then removes from the fragment root only declarations whose decoded name and value equal a binding the parent already holds (`strip_marker_root_namespace_declarations`, `document.rs:4152`, compares `(name, value)` pairs from `apply_namespace_declarations`, `:3235`). A removed declaration therefore binds a prefix to the URI already in scope at that position, so the in-scope namespace set of the fragment root is unchanged. That holds for every consumer of the binding, including QName-valued attributes such as `mc:Ignorable` and `mc:Choice/@Requires`, because those resolve against the in-scope set and not against the element's own attributes.

- **Prefix rebound to another URI.** A fragment declaration that differs from the parent's binding is kept (pair inequality). A binding the item itself changed is closed onto the fragment from the item scope first and is kept unless the parent binds it identically. Correct. In a main part the writer removes `w:tc` declarations on save, so this axis is reachable only in related parts, where A5 covers it.
- **Default namespace.** The key is `xmlns` and `update_story_namespace_scope` drops an empty value, so `xmlns=""` is never stripped. Correct by reading. A default-namespace main part is refused before the splice on both trees, so the axis is reachable only in related parts.
- **`mc:Ignorable` naming a stripped prefix.** Safe for the reason above. Observed on the prototype with a paragraph that declares `w14` for its own `w14:paraId` and `mc:Ignorable`, under a root that binds `w14` after the writer re-roots it. The `NsReader` pass, extended to value prefixes, finds nothing unresolved.
- **Paired branch.** Both ranges are computed on the unspliced source and spliced in reverse, and each strips against its own parent (Choice or Fallback). Correct, A4 and M3.

## Defects

### D1, the re-edit criterion does not exercise an item that already carries redundant declarations
`DESIGN/F-X320-design.md:182`, `:201`, `:190`

A2 takes "the A1 story output reopened and edited again". On the fixed tree the A1 output is the 878-byte writer part, whose cell paragraph has no declaration (`f320-proto-run3.log`, `P1-custody-story ... xmlns 4`). C4 claims to reject "a rule that strips only what the old item did not declare", and A2's Consumers column says "Re-edit of a part saved before the fix, which carries the four declarations on the item". Neither is true of the fixture as specified, so a wrong rule that keeps the old item's own declarations passes A2. The fix does handle the real case. With the predecessor's 1180-byte part (d63e1705) as input, the prototype saves 864 bytes e8f3bc18 with no declaration below the root, while the predecessor saves 1166 bytes 6c89c81b. Build A2's input from that predecessor part, for example P1 with `first cell` replaced by `FX286_RELATED_CLOSED` (`document.rs:58153`), and keep the A1 output leg only as a second row.

### D2, behaviourally identical replacement publishers are outside the consumer map
`DESIGN/F-X320-design.md:15`, `:138-143`, `:263`, `crates/rdocx/src/document.rs:34038-34046`, `:34196-34201`

The closure claims every publisher was found by `grep -n "replace_story_content("` (plan:263). `design.md` Contract closure item 2 requires the search "by behavior as well as helper name". Two more functions replace an existing story paragraph with exactly the cause at plan:13, a `serialize_content_fragment` result closed with the item scope and spliced, with no parent-scope strip:

- `insert_story_run_staged` (`document.rs:34024`, splice `:34043-34045`), reached by `insert_field` (`field.rs:642`), `insert_picture_with_options_at` (`document.rs:36040`), `create_footnote_at` (`:40699`) and `create_endnote_at` (`:40808`).
- `anchor_story_range` (`document.rs:34049`, splice `:34198-34201`), reached by `add_story_bookmark` (`comments.rs:759`), `add_story_proofing_range` (`:827`), `move_story_range` (`:1061`) and `add_story_comment` (`:1609`, whose comment move normalizes the part).

On P1 cell (0,0,0,0), `insert_field`, `add_story_bookmark` and `create_footnote_at` each save the cell paragraph with the same four declarations on both trees (1231, 1233 and 1260 bytes). These are story-level editors writing a cell paragraph with redundant declarations, which is the registered title. The new helper applies to them unchanged, because each splices over an existing item at a known offset. Add both functions to the Approach, the Consumer map and an A-ID with an exact-byte leg each, or record an explicit user-approved exclusion. Under the user's direction that logged findings are fixed in this sprint, the first is the expected route.

### D3, the F-X286 retirement list is incomplete and pinned to superseded files
`DESIGN/F-X320-design.md:163-169`

The plan cites overlay m15 (948f6158) and "controller revision 5 (`scripts/f286_controller.py`, sha256 225535a4)". The overlay is now m16, `F286/overlay/PRIVATE.rebuild-m16-bundled-font-sources.patch`, sha256 c7136163 (`F286/M16-RESULTS.md`), and `F286/scripts/f286_controller.py` is now revision 6, sha256 30e279e2. Revision 5 is kept as `f286_controller.rev5.py`. Every identifier the plan lists exists in both m15 and m16 with the same occurrence counts, so the names carry over. The list still misses items in both overlays and in the controller, and following it "exactly" (plan:163) leaves dead code and a crash:

- Overlay, Native `document.rs`, present in m15 and m16: `memory_native_f286_p1_pair` and `memory_native_f286_p1_saved` (m16 patch lines 7706 and 7731), which become unused once the three checkpoints return to `memory_native_checkpoint` and `assert_eq!`. `memory_native_f286_p1_control` (:8945), `memory_native_f286_panic_message` (:8928, used only by the P1 control and mutant), and the test `memory_native_f286_p1_main_part_difference_control` (:8999, pass 2 N3, mode 2 of `F286_P1_EXTRA_DIFFERENCE`). Unused test helpers fail `cargo clippy --all-targets -- -D warnings`.
- Controller: the final summary `print` reads `record["retained_p1"]["exact_match"]` (revision 5 line 526, revision 6 line 648). Removing the block at plan's `:360-367` without it raises `KeyError`. The module docstring paragraphs that describe P1 (revision 6 lines 51-70) and the "Review pass 11 N2" comment (line 642) also go.
- Line citations. Revision 6 places the constants at 100-111, the exact-match block at 433-440, the unexpected-receipt guard at 521-522 and the outcome label at 642-644. The plan's 90-101, 360-367, 400-401 and 520-522 are revision 5 lines at a path that no longer holds revision 5.
- Custody script `F286/scripts/m13_n3_mutant.py`, the pass 2 N3 mutant for the exact P1 assertion, has no purpose after retirement.
- Proof obligation. The plan's evidence is the saved main part under the default policy (`P1-custody story_equals_direct true`). The overlay checkpoints also compare prepared packages and run under every direct-commit policy. State that the retirement revision must show `metadata-direct-cell-prepared-versus-story`, `metadata-direct-cell-saved-bytes` and `metadata-direct-cell-saved` exact under Normal and the five per-endpoint policies on an F-X320 base, not only that P1 no longer appears.

## Smells

### S1, the `NsReader` contract is unrun in the design evidence and narrower than the cases it is cited for
`DESIGN/F-X320-design.md:155`, `:183-184`, `:202`

No design probe ran an `NsReader` pass (`DESIGN/probes/probe_f320.rs` reopens with `Document::from_bytes` only). I ran one over the recorded parts. It is discriminating: the M2 header part (987 bytes, e5832412) has `wp` unbound on three elements and `r` unbound on `a:blip/@r:embed`, while the base and prototype parts are clean. A5's exact bytes reject M2 independently. Two gaps remain. Element and attribute name resolution does not see `mc:Ignorable` or `Requires` values, which are the namespace uses C5 is about, so specify the value-prefix check as well (each whitespace token resolved as a prefix in scope). C5's second rejected implementation, "drops `w14` while `Requires` uses it under a root that lacks it", is not exercised by A6, whose root binds `w14`, and cannot be in a main part because the writer re-roots it (A6's saved root declares five prefixes). Move that claim to a header fixture whose root lacks `w14`, or delete it.

### S2, Q-F320-2's inventory names one sibling where there are several
`DESIGN/F-X320-design.md:142`, `:215`, `:263`, `:270`

The plan calls `insert_content` "the one sibling placement left unchanged". Insertion publishers that place a writer-closed fragment with no parent-scope strip also include `append_fragment_to_story` (`document.rs:35979`, used by `add_hyperlink_to_story` at `:36823`), `insert_picture_candidate` (`:36370`), the header and footer branch of `insert_html_fragment` (`:40210-40216`), and possibly `import_fragment` (`:40292`) and `clone_content` (`:40374`) when the fragment's closure repeats destination bindings. `insert_content` into the P1 cell story saves `<w:p xmlns` with four declarations (1207 bytes, da61e6bb) on both trees. The Q-F320-2 decision needs this full list and the observed bytes for each, and HLD 04's "Local namespace declarations and unrelated destination XML survive insertion" (`docs/hld/04-opc-and-packaging.md`, cross-document block fragments paragraph) needs a sentence if insertion strips.

## Nitpicks

- `DESIGN/F-X320-design.md:132`, `:245-247`. "This is a patch-level output change, declared under Hash harness", while Hash harness says the harness is unchanged. Say that the declared delta is a shipping output change outside the harness, which answers the backlog's "needs a declared hash delta" (`docs/hld/14-development-backlog.md:9458`).
- `DESIGN/F-X320-design.md:184`. A6's input root "binds `w`, `r`, `mc` and `w14`", but the `opened()` round trip adds `wp`, and the saved root declares five prefixes (`DESIGN/logs/f320-parts-proto/control-alternate-content.xml`).
- `DESIGN/F-X320-design.md:186`, `:226`. A8's new expectation was not observed, because the prototype full run stopped at the earlier `contains("<w:p xmlns:mc=")` assertion (`f320-proto-lib-full.log:1513`). This pass observed it on the prototype: both parts contain `<w:p><q:extension`, byte-equal at 764 bytes.
- `DESIGN/F-X320-design.md:206`. The default-namespace axis is unreachable in a main part, where a modified default-namespace document is refused before the splice on both trees. Say so, and that the `xmlns` key matters only for related parts.
- `DESIGN/F-X320-design.md:236`. The HLD 04 sentence should name the root-only rule, "declarations on the replacement's root that repeat a binding its parent holds are dropped", so it does not read as contradicting the insertion paragraph's "Local namespace declarations ... survive insertion".

## Rulings on the open questions

| ID | Ruling |
|---|---|
| Q-F320-1 | A, the shared splice. The cause is shared and tables and the paired branch show the same bytes. Extend A to the two replacement publishers in D2, which have the same cause and take the same helper. |
| Q-F320-2 | It belongs in S96.1, not logged (C is out under the user's direction). Fold it into F-X320 (A), re-sized from S to M, because the cause is the same missing parent-scope strip, the strip is the same helper applied against the owner's scope at the boundary, and two stories editing the same `document.rs` placement functions in one sprint would each declare an output delta over the same parts. The folded plan needs the S2 inventory with an exact-byte A-ID per publisher class and the HLD 04 insertion sentence. Registering a separate S96.1 F-ID (B) is acceptable only if the INT wants the smaller commit, sequenced directly after F-X320. |
| Q-F320-3 | Agree, F-X320 first, then one F-X286 overlay revision on m16 that retires the corrected D3 list, with its own independent review. Until that revision exists, an F-X286 overlay rebased onto F-X320 fails by design: the Normal child's receipt no longer equals `RETAINED_P1` and the five per-endpoint tests assert the retained difference. Record that window explicitly. |
| Q-F320-4 | A, local. Name the worker's own virtualenv, interpreter and `CARGO_TARGET_DIR` for `maturin develop` (the shared target rule in the user's memory), and the exact `pytest -k` selector. |

## Not found

- Correctness of the placement rule. No wrong strip found on rebound prefixes, redundant redeclarations, `mc:Ignorable` on the paragraph, paired copies, or an item carrying redundant declarations. Every saved part resolves under `NsReader` with value prefixes included.
- Scanner refactor. `story_namespace_frames_at` returns the parent scope by `pop` at the matching offset, so the existing callers see the same map and the FX237 and a9 counters run the same work. `grep` finds 90 call sites under `crates/rdocx/src` at 5966c8a2, where plan:75 says 91.
- Callers of `replace_story_content`. The eight call sites at `document.rs:38924`, `:39847`, `:39906`, `:42372`, `:42408`, `:42453`, `:106319` and `:106340` all reach the two changed splices, and Python reaches them only through Native.
- Hash harness. `generate_all_samples.rs` reaches none of the changed routes, and the recorded check on the prototype matched 49 entries.

Verdict: revise
