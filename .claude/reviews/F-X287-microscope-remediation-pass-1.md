# F-X287, remediation (canonical failure repair), pass 1

**Reviewed**: the uncommitted working tree of `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x287-claude`, branch `work/f-x287-claude`, HEAD and Base `b92a5b12`. 5 files, +86 and -14. `git diff | shasum -a 256` is `03f960cc88aed0d72010fe2504d8078f284da54cc9521f3a044ed9ec8b498fbb`, equal to the frozen `remediation.diff` in custody. The worker `comparison.rs` hashes to `23533230...b428b8aa3`, equal to the pre-mutant and post-restore values in `logs/m*-restore.txt`. Aspects: correctness, contract, panics, ooxml, tests, structure.
**Verdict**: 0 defects, 0 smells, 5 nitpicks

## Contract read

- `.claude/plans/F-X287-design.md` in the canonical repo. I read lines 30, 39, 44, 46, 90 to 92, 96, 115 and 127, the A287-8 row at line 220, and "INT clarification, canonical failure remediation, 2026-11-12" at lines 668 to 678 (`8d2ae2b5`).
- `docs/sprints/CURRENT_SPRINT.md:298`, "F-X287 remediation transfer". Ownership moves to claude, and no obligation or acceptance row changes.
- The investigator's `s961-f287-rc-1/RESULT.json`, `candidate-complete.diff`, `probe-fallback-variants.rs` and its logs.
- The remediation's `RUNS.json`, scripts and `logs/`.
- Predecessor source `4172e43f:crates/rdocx/src/comparison.rs` for `rewrite_note_marker_pair`, `settle_footnote_custody` and `project_resolved_note_tombstones`.

The product hunks equal the investigator's candidate line for line. The only product difference is the comment word "rename" for "rewrite". The test hunks add the per-segment checks of pin 7 and the `>payment<` count asserts. No file the diff touches has changed between Base `b92a5b12` and the current sprint head, so there is no integration drift on these paths.

## Defects

None.

## Smells

None.

## Nitpicks

- `crates/rdocx/src/comparison.rs:27220`, the new comment says every split segment "carries the source header with its own fresh id". The first non-reference segment keeps the original source opening and id 12, which the pre-existing assertion at `:27213` pins and the writer does at `:7227`. Only reference and later segments get a fresh id (`:7223`). The plan wording at `.claude/plans/F-X287-design.md:678` has the same imprecision. Both should say unique ids, with the first surviving original segment keeping the source id. The pin itself is right.
- `crates/rdocx/src/comparison.rs:27230`, the per-segment check proves header attribute copy (`p:keep`) but not namespace closure, which is the reason line 678 gives for copying the header. `XmlTree::parse` does not reject unbound prefixes, so a writer that copied `p:keep` but dropped the copied `xmlns:p` would still pass. Asserting the `xmlns:p` declaration per segment, or landing the investigator's aliased `q:ins` probe, would discriminate it. The pin does reject the minted `w:` wrapper (option B), which is the rejected alternative.
- `crates/rdocx/src/comparison.rs:6200` to `:6252`, the in-place rename is byte-exact to the predecessor only for canonically spelled openings. The predecessor (`4172e43f`) rebuilt each opening through `BytesStart` and rewrote every W bookmark inside `marker.span`. The remediation splices only the changed id and name values into the source bytes of the two endpoints. Inputs that differ are an opening with extra attribute whitespace, single quotes, a space before `/>`, or an entity-escaped id or name with an unchanged value, plus an ordinary bookmark nested inside a legacy nonempty interval. In each case the remediation keeps the source spelling and leaves the nested bookmark alone, as HLD04 `:1994` and plan line 96 require. Recorded so that "unchanged legacy behaviour" (line 30) is read as semantic, not literal predecessor bytes.
- `crates/rdocx/src/comparison.rs:6180`, `close_scope: bool` reads as a bare `true` or `false` at the two call sites (`:5765`, `:6290`). A two-variant enum, or a comment at each call site, would make the relocation and rename roles readable where they are used. This is a matter of taste. The doc comment at `:6254` covers it.
- `RUNS.json:134`, the Python configured-A record ("14 passed") has no retained command showing `RDOCX_FX287_ACTUAL_A` was set. `env.sh` unsets it and `py.sh` never sets it, and the fallback now passes too, so the log alone cannot tell the routes apart. I closed this independently, see challenge 3. The Rust configured runs are covered by `controls.sh:11` and `:12`.

## Challenge results

### 1. Fix 1, `close_scope` in `note_marker_endpoint_xml`

- **Callers.** There are exactly two (`comparison.rs:5765`, `:6290`).
  - `:5765` is `retain_footnote_tombstones` relocating a lost unit's endpoints from `unit.body_source` into a new paragraph or the root. It passes `true`, which keeps the Base behaviour: the complete `source_scope` is closed through `close_note_fragment` (`:6258` to `:6274`). This is what line 127 asks for.
  - `:6290` is `rewrite_note_marker_pair`. Its three callers are all in-place renames. `:5878` renames the unit's own N in the notes part after a relocation token collision. `:6545` and `:6563` are input reconciliation in `reconcile_footnote_custody_inputs`. It passes `false`. That matches line 96 and the existing comment at `:6543` ("Do not namespace-close an unchanged endpoint in place").
- **Equal identities.** When token and pair id are both unchanged, `raw` is the exact source slice and the splice block is skipped (`:6200`). The HLD04 sentence about exact bytes still holds.
- **Edits.** When the identity changes, only W-qualified `id` (when the pair id differs) and `name` on `bookmarkStart` (when the token differs) are spliced, and each source range is proved by the check before `:6250`. For a legacy marker `note_marker_identity` with `topology == None` gives the same `_rdocxCmpNoteF{token}P{o}{e}{family}` string the predecessor wrote.
- **Publication trace.** `replace_endpoint_ranges` (revision.rs:418) is length-agnostic, so shorter unclosed replacements shift roots correctly.
- **Discrimination.** m1 (rename closes) reddens only `issue430_comparison_original_custody_names_and_ids_win_for_same_owner`. m3 adds `fx287_related_container_loss_closes_namespace_and_resolves_root_collisions` when relocation stops closing. Since m1 alone does not redden the relocation test, its m3 failure comes from the relocation flag. So both wrong behaviours are rejected. No test isolates the `:5878` N-rename path on its own flag, but it shares the single call site that m1 exercises.
- **Other publishers.** The remaining `close_note_fragment` callers (`:5374`, `:6641`, `:6890`) close whole note owners for cross-part moves and envelope reads, not marker renames. No other path renames custody endpoints.

### 2. Fix 2, the `footnote_work_pending(after)` gate

- **Persisted rule.** The persisted retention rule is `footnote_work_pending` (`:5403`). `settle_footnote_custody` (`:5901`) calls it at `:5908` and `:5952`, and retires markers only when it is false. The integration changed persistence to this rule but left the projection on the predecessor's unit-only gate. The remediation aligns the two.
- **Superset.** The new gate is a superset of the old one. `unit.revisions` come from `footnote_owner_work`: revisions inside the normal owner's inner range, plus the revisions of that owner's reference sites. `footnote_work_pending` checks every normal owner's inner range and every reference site revision. So the old gate being true implies the new gate is true. The change only adds projection where unbound note work is pending, which is the line 90 to 92 case.
- **What it removes.** The projection retires only `projected`, the selected units (`:7618`). It refuses unless each still exists in `current` with no revisions and the same bits. Unselected and zero-revision units are only checked for byte-identical survival, never removed. A tombstone that must persist is never projected away.
- **Staging only.** Both callers operate on `clone_for_staging()` copies: `verify_footnote_destination` at `:7261` returns `Result<()>`, and `resolved_package` at `:7541` returns a `NormalizedPackage`. The projection feeds only the comparison postcondition and never the persisted output.
- **Validation still runs.** `validate_footnote_custody(after, All)` at `:7559` still runs before the gate, unconditionally. The settlement writer keeps its validations at `:5896` and `:5964`.
- **Discrimination.** m2 reddens `issue430_comparison_retained_tombstone_before_reference_only_insertion` only.
- **Other gates.** No other global unit-only pending gate remains. The remaining `unit.revisions.is_empty()` uses at `:5547`, `:5568` and `:5598` are per-unit.

### 3. The three fixture fallbacks

- **The refusal is generic.** The investigator's `probe-fallback-variants.rs` logs show it. At predecessor `4172e43f` and at `64846d79`, variants with an ordinary bookmark name or no inner bookmark refuse through `replace_text` with the same "existing tracked revision" error, and compare Ok through the raw fixture. The Python probe log shows the cause: `try_replace_text` adds `r`, `mc` and `wp` to the minimal `xmlns:w` root. Note custody is not involved.
- **Native** (`integration_test.rs:44325` to `:44371`). The fallback still builds the legacy `_rdocxCmpNoteF5P11B` nonempty interval, still asserts the interval shape, still runs compare, `accept_all` and settlement, and builds the edit from the same raw body with one asserted `>payment<` replacement.
- **CLI** (`integration.rs:10037`). The route predicate is `std::env::var(..).is_ok()`, which matches the source selection at `:10005`. The fallback patches only the main part and rewrites the package. It still drives the CLI `compare` with empty diagnostics and input-unchanged checks.
- **Python** (`test_core.py:20925` to `:20968`). The fallback rebuilds the ZIP and does not raw-patch it, as the existing comment requires.
- **Configured route unchanged.** In all three, the configured Word A route is untouched: `fallback_edited` is set only in the no-env arm.
- **Independent Python check.** I ran `test_fx287_public_authentic_legacy_nonempty_A_safe_operations` in the retained venv, whose installed native module is `c088642a`, the fixed wheel `f5174ed5` member. With no env it passed, and with `RDOCX_FX287_ACTUAL_A` set to A (`794a4c43`) it passed. With the env set to a decoy file it failed at the A hash assertion, which proves the configured arm reads A.

### 4. The two pins

- **Pin 6** (`integration_test.rs:41313`). `_rdocxCmpN1F1P01D01O00000005N` parses under the line 39 grammar as token 1, P01, D01, owner 5, family N. It is the V1-only fresh producer output of line 115, and it is stronger than the old `P01N` substring.
- **Pin 7** (`comparison.rs:27220` to `:27237`). Pin 7 asserts three revision segments, unique ids, `p:keep` in every opening, a segment holding the reference, and three `p:keep` copies. This matches the writer (`:7220` to `:7229`): the first non-reference piece keeps `old_open`, and the reference and later pieces get `note_revision_opening` with a fresh id and the copied header. It agrees with the recorded rule apart from the "fresh" wording for the first segment (nitpick 1).

### 5. HLD04

`docs/hld/04-opc-and-packaging.md:1994` to `:1997` is accurate. A real identity change edits only qualified id and name values in place, and only relocation closes the complete scope. The replaced sentence is not duplicated elsewhere in `docs/hld`. Fix 2 needs no HLD change, because `:2049` to `:2050` already states that tombstones remain while another admitted note transaction is pending.

### 6. Watermark failure

- **What fails.** `document::watermark_tests::watermark_renders_behind_body_text_on_every_page` (`fixed-ctl-lib-full.log`) fails with left `[10462573509370717484 x5, 11920620603296833402]`. That is identical to `.claude/reviews/F-X314-composition-pass-1.md:33`.
- **Attribution.** `s961-fail19-1/RESULT.json` attributes it to F-X290 behaviour commit `78a3c9dc`. The `s961-f290-remediation-1` runs show it RED at that Base and GREEN after the withdrawal. `41403565` is not an ancestor of `b92a5b12`.
- **Rendering cannot be affected.** The test builds `Document::new()`, sets a text watermark, adds one paragraph and renders. It never compares, resolves revisions or touches footnotes. Every product line of the diff is inside comparison custody helpers, which only `compare` and revision resolution with note custody reach. The diff touches no layout, font or PDF path.

## Evidence limits

- **Suites run on this worker.** The full `rdocx --lib` run is on this worker: 1208 passed, with only the watermark failure. For `integration_test`, `regression_test`, `rdocx-cli` and Python, only the `issue430|fx287` selections ran here. The investigator's full integration, regression and CLI runs used the same product hunks on `64846d79`, which is 98 commits older and has 1459 changed lines in `comparison.rs`. So the broad A287-8 "unaffected rows" claim rests on the lib full suite and the selections until `/verify` runs the full gate.
- **Wheel source identity.** The fixed wheel was built at 00:02 and the mutants ran at 00:29 to 00:31, then restored to the same hash. The wheel record has no source hash, so its source identity rests on the timeline.

## Not found

- **correctness.** No wrong logic in either fix beyond the nitpicks.
- **contract.** No obligation dropped. Lines 30, 96 and 127 and A287-8 are served as described.
- **panics.** No new `unwrap`, `expect`, indexing or arithmetic on untrusted input in product code. The new test `unwrap`s are on fixture data.
- **ooxml.** In-place rename keeps child order, prefixes and scope. Relocation still closes the scope.
- **tests.** All seven targets were RED at Base and are GREEN fixed. m1 to m3 each redden the expected test.
- **structure.** No new trait, generic, wrapper, file or feature flag.
