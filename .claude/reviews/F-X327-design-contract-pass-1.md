# F-X327, design contract, pass 1

**Reviewed**: `F-X327-design.md` draft revision 1 (sha256 2fd8cda91df6a18d663331f6dc5c76b305463483234ef2c10e4b329136b63101, 216 lines), with its prototype `proto/f327-fix.diff` (853a2b88), the planned test `probes/fx327_planned_test.rs` (e2280b21), mutants M2 and M3, the six python-docx fixtures and their logs. Every artifact hash in `logs/artifact-sha256.txt` verified. Source read at canonical `sprint/s96.1` 8af7366b.
**Reviewer**: independent design contract reviewer, not the drafter
**Verdict**: 0 defects, 3 smells, 4 nitpicks

## Pin check

The draft pins f9618d84. `git diff --stat f9618d84 8af7366b -- crates Cargo.lock Cargo.toml scripts` is empty, so `crates/rdocx/src/field.rs`, `crates/rdocx/src/document.rs`, `crates/rdocx/tests/regression_test.rs` and every other cited source file are unchanged. Applying `proto/f327-fix.diff` to the 8af7366b `field.rs` gives sha256 85c4d0b7, the value the draft states. Between the pin and canonical, `docs/hld/14-development-backlog.md` changed only the F-X320 text and appended F-X328 and F-X329. F-X327 stays at `:9520-9528`, `docs/sprints/BACKLOG.md:909` and `docs/sprints/CURRENT_SPRINT.md:66`. The intake section moved to `CURRENT_SPRINT.md:346-348`.

## Defects

None.

## Smells

### S1, the decisive "layout inclusion, not reference type" rule has no local discriminator, and C4 and C5 rest on design probes only
`F-X327-design.md:150-153`, `F-X327-design.md:165-170`, `crates/rdocx/src/field.rs:3261-3266`

The plan chooses "not laid out" because it "follows exactly the inclusion rule layout applies" (`F-X327-design.md:88`). The most plausible wrong implementation keys the new branch on the cause as the Problem section words it: a part named by a `w:type="even"` reference while `w:evenAndOddHeaders` is off. Call it M4. The planned fixture cannot tell M4 from the fix, because its even parts are only ever even and its odd part is never even. I built M4 on the 8af7366b export, with the condition replaced by "settings off and some even reference resolves to this part".

- **Observed, the planned test under M4**: `field_updates_accept_even_stories_while_even_and_odd_headers_are_off` passes (1 passed). M4 survives.
- **Observed, an aliased section** `<w:headerReference w:type="default" r:id="rId1"/><w:headerReference w:type="even" r:id="rId1"/>` with a SEQ in the shared header, setting off. The fixed source gives `SEQ Figure=>Resolved("Error! Main Document Only.")`, because the part is laid out through its default reference. M4 gives `KeepStored`. So one aliased leg kills M4.

The plan asserts the alias outcome as an omitted axis (`F-X327-design.md:153`) without evidence. C4 and C5 (`F-X327-design.md:150-151`) also name design-probe rows as their evidence, but none of them is in the planned regression. These rows are the explicit `w:val="0"`, the retyped first part, the plain-text even header, the unreferenced footnote and the first reference without `w:titlePg`. `.claude/WORKFLOW.md`, "Acceptance contracts and composition checks", treats the test matrix rows as local regressions unless an external oracle is needed.

A second plausible generalization, M5, treats every inactive variant uniformly. It would give a `first` reference without `w:titlePg` the `None` branch too, and turn its SEQ from `Error! Main Document Only.` into `KeepStored`. `header_footer_rel_ids_for_layout` (`crates/rdocx/src/document.rs:53653-53665`) keeps first references whatever `titlePg` says, so the fixed source keeps the physical result. This was not run here. It follows from the code.

Repair: in the single planned test, add two legs. One is the aliased default-and-even header with the setting off, expecting the laid-out SEQ result. The other is a `first` reference without `w:titlePg`, expecting the same. Add M4 and M5 to the mutant row of the Test plan, with sha256 and verified restore like M2 and M3. Either fold the explicit `w:val="0"` leg into the same test, or state why the existing `CT_Settings::even_and_odd_headers` reader (`crates/rdocx/src/document.rs:49101-49105`) makes it unaffected. This adds no new test binary.

### S2, the registered title understates the defect, and the planned commit subject and HLD impact diverge from it
`F-X327-design.md:1`, `F-X327-design.md:180`, `F-X327-design.md:203`, `F-X327-design.md:215`, `docs/hld/14-development-backlog.md:9520`

The title "Evaluate fields in a first-page header part retyped as an even header" describes the synthetic reproduction. The plan itself shows that the defect is any even header or footer reference while `w:evenAndOddHeaders` is absent or off, and that python-docx 1.2.0 writes this by default. The draft recommends keeping the registered title but committing as `F-X327, evaluate fields in even headers and footers that layout leaves out`. CLAUDE.md fixes the commit subject as `F-XXX, short title`, so that leaves the commit, the backlog and the trackers disagreeing about what F-X327 is. Under the alternative, a retitle, the HLD impact line `docs/hld/14-development-backlog.md: none` (`F-X327-design.md:180`) is wrong, because the story heading lives in that file.

Ruling: retitle as "Evaluate fields in even headers and footers while even and odd headers are off" in every carrier. Those are `docs/hld/14-development-backlog.md:9520`, `docs/sprints/BACKLOG.md:909`, `docs/sprints/CURRENT_SPRINT.md:66`, the plan heading and the commit subject. Add one sentence to the backlog body recording outcome (a). There is a precedent: the INT retitled F-X318 in every carrier on the same day (`docs/sprints/CURRENT_SPRINT.md:340`). Then list `docs/hld/14-development-backlog.md` in HLD impact.

### S3, the Word-saved document the backlog names is dropped from the acceptance contract without a recorded decision
`F-X327-design.md:141`, `F-X327-design.md:214`, `docs/hld/14-development-backlog.md:9528`

The backlog asks to "first establish with an authored even header, and a document Word saves with odd and even headers, whether rdocx refuses input Word accepts". The draft covers the authored even header with python-docx 1.2.0, LibreOffice 26.2.5.2 and ECMA-376. It moves the Word-saved document to Q-F327-2 as "Open, non-blocking ... not as a gate", and maps it to no A-ID. The Word 16 corpus document it cites, `redlined_no_footer.docx`, is a `first` analogue, not an even one. `.claude/WORKFLOW.md` and `/design` ("Preserve the whole acceptance contract") say that missing native evidence does not narrow a promise, and that a reduction needs an explicit decision.

Ruling on the substance: the Word check does not decide the outcome. Outcome (b) required both "only the synthetic shape refuses" and "Word would not write it". The python-docx rows already falsify the first conjunct, so outcome (a) stands without Word. The Word check is still a backlog-named observation, so it cannot just disappear. Repair: answer Q-F327-2 explicitly, so that the INT records it as non-gating for approval and completion, with the reason above. Add an A7 row with "Word 16.115 session, pending, non-gating" as its final evidence, so the observation stays on the record. If the INT prefers to drop it, it needs the backlog sentence updated in the same change.

## Nitpicks

- `F-X327-design.md:124`, the overlap inventory names F-X321, F-X322 and F-X324 to F-X326. At 8af7366b the sprint also carries F-X320 (story editor, `crates/rdocx/src/document.rs:39889`), F-X328 (rpptx tests) and F-X329 (template range header copies, `crates/rdocx/src/template.rs`). None is registered against `field.rs:3261-3266` or `header_footer_rel_ids_for_layout`, and the content-based re-pin conditions would catch an overlap. Still, name them, F-X329 especially, since it changes header references.
- `F-X327-design.md:47`, comments take `vec![None; paragraphs.len()]` at `crates/rdocx/src/field.rs:3282-3284`, not `:3280-3282`.
- `F-X327-design.md:179`, the HLD 10 sentence could also state the consequence Q-F327-1 accepts, "SEQ and REF there keep their stored display", so a reader of HLD 10 does not have to infer it from "without a physical owner".
- `F-X327-design.md:88`, "the same `input.story_part_names` the layout built" is slightly broader than "the inclusion rule". Membership also requires that `CT_HdrFtr::from_xml` succeeds (`crates/rdocx/src/document.rs:55227`, `:55248`), and a failure is dropped silently. I probed whether that path reaches the new branch. Six malformed variants of an active default header were tried: an undefined entity in a root attribute, a bad character reference, an undefined entity in an unknown child, an undefined entity in text, a bad `w:jc` value and a duplicate root attribute. In five, `legacy_story_paragraphs` refuses first with its own error (`crates/rdocx/src/field.rs:19244-19246`). In the sixth, both parsers accept the part and it is laid out. None reached the relaxed arm. One sentence recording that the parse-drop path is pre-empted would close the question for the implementer.

## Rulings on the INT's questions

### Is the diagnosis right?

Yes, checked against source.

- `field_story_parts(source, true)` (`crates/rdocx/src/field.rs:1004-1037`) lists every internal header and footer part any section references, of every type, through `referenced_header_footer_parts` (`:18862`).
- `build_layout_input` admits a header or footer relationship only when `header_footer_rel_ids_for_layout` contains it (`crates/rdocx/src/document.rs:55219`, `:55240`). That function drops `HdrFtrType::Even` while `even_headers_enabled()` is false (`document.rs:53653-53665`). So `story_part_names` has no entry for an even-only part.
- `owners` is then empty, the header and footer arm yields an empty vector (`field.rs:3261-3266`), and `evaluate_story` refuses on the count (`field.rs:17536-17542`).
- `first` references are not filtered, which is why `pd-first-titlepg-off` evaluates.

The python-docx 1.2.0 citations (`docx/section.py:71-77`, `:446-450`) and the base logs support "default python-docx output". In `logs/f327-python-docx-fixtures.log` the published 0.17.0 refuses `pd-even-setting-off`.

### Does "not laid out" keep the guard for a laid-out part that lost its nodes?

Yes. For a part present in `story_part_names`, the `else` branch is the unchanged `owners.first()...unwrap_or_default()`. A laid-out part with no nodes still yields an empty vector, and the count guard still refuses. Testing `owners.is_empty()` instead would silence exactly that case, so the draft's choice is right. The parse-drop path is the only other way to be absent from `story_part_names`, and the fourth nitpick shows it does not reach the new branch on the inputs I tried. The predicate also matches an existing concrete policy owner. `page_field_updates` already decides header and footer placement by `input.story_part_names` membership (`crates/rdocx/src/field.rs:3546`), and an absent part simply gets no physical paths there. Evaluation now agrees with the page-field route.

### Is the SEQ outcome consistent with HLD 10?

Yes. Approve Q-F327-1. `docs/hld/10-bindings-spec.md:2783-2785` limits SEQ and REF to "qualified physical related and selected text-box owners", and promises "a stable stored-display fallback". An even part that layout leaves out has no physical owner, so the stored display is retained with the existing diagnostic. The text-box arm already does the same when no unique physical node matches (`crates/rdocx/src/field.rs:3386`). The laid-out odd header keeps `Error! Main Document Only.`, which M2 protects (`logs/f327-planned-M2.log`, plus 3 existing controls RED in `logs/f327-M2-regression-controls.log`). The dirty cache after `update_fields` (A3) is the ordinary consequence of a stored-display fallback.

### Footers, first-page parts without titlePg, mail_merge

- **Footers**: covered. The even footer is in the fixture, and M3 (headers only) is RED at A1, A3 and the merge half of A4 (`logs/f327-planned-M3.log`).
- **First-page parts without `titlePg`**: unaffected by the fix, since they are laid out and take the unchanged arm. That is shown only by the design probe (`logs/f327-proto-probe.log`, `pd-first-titlepg-off`), which is why S1 asks for a local leg.
- **`mail_merge`**: covered by A4, RED on the predecessor. `mail_merge_sections`, `save_with_field_updates`, `to_bytes_with_field_updates`, `update_all_fields`, Python `update_fields` and CLI `fields update` all reach `evaluate_fields_with_policy` (`crates/rdocx/src/field.rs:3168`, `:4011`, `:5115`). One Rust regression is enough for them, with the CLI shown on both binaries as design evidence. The other inventory guards, `field.rs:12118` (TOC, main story only) and `field.rs:17417` (main bookmarks), do not read header parts.

### Are M2 and M3 enough?

No. They protect the laid-out arm and the footer arm, but not the predicate. M4, observed above, survives the planned test and is killed only by an aliased leg. M5 is killed only by a first-without-`titlePg` leg. See S1.

### Should the title change?

Yes. See S2.

## Not found

- **correctness**: no defect in the proposed branch. `vec![None; paragraphs.len()]` is a supported evaluator state, used for comments (`field.rs:3283`) and for unmatched text boxes (`field.rs:3386`). `register_paragraph_fields` takes `Option<SourceNodeId>`, and `evaluate_field` returns outcomes rather than errors, so no new refusal is introduced.
- **contract**: every route in the consumer map has an entry point. Semver is unchanged. The Risk routing rows are correct.
- **panics**: the change adds no indexing or unwrap.
- **ooxml**: no XML is written by the change. Caches are written by the existing update path, as A3 shows.
- **hash harness**: the samples call no field evaluation route.

## Evidence and cleanup

Probe: untracked `crates/rdocx/tests/zz_review_probe.rs` in a `git archive` export of 8af7366b at `/private/tmp/s961-f324-327-cp1-export`, own target `/private/tmp/s961-f324-327-cp1-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, oracle bin first on PATH. The fix was applied from `proto/f327-fix.diff` (field.rs 85c4d0b7). M4 replaced its condition with an even-reference-and-setting-off predicate. The planned test was compiled into the probe binary unchanged, with `top_level_field_caches` copied from `crates/rdocx/tests/regression_test.rs:10443-10459`. Both paths were removed with `rm -r` after the run.

Verdict: revise
