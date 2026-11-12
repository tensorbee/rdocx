# F-X316 design contract review, pass 2

Independent review of revision 2 of `F-X316-design.md` (sha256 68d095fd, 336 lines) against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass". Revision 1 (`F-X316-design.rev1.md`, 9d3a829a) was used for diffing. The reviewer is not the author and ran no builds. Evidence read:

- `probes/probe_f316e.rs`
- `logs/f316e-{base,proto}-run3.log`
- `logs/f316-m6-inloop.diff` and `logs/f316b-m6inloop-run1.log`
- the export `/private/tmp/s961-f316-f317-design-export/m6inloop`
- source at canonical HEAD ce801eb3

Binding decisions applied: Q-S961-INT-21 (proper fix) and Q-S961-INT-28 option A (one reopen at the end).

## Verdict

Approvable after one small fixture correction. Zero Defects, one Smell, five Nitpicks. Every pass 1 finding is closed against source and logs. No item the drafter marks unverified leaves an acceptance row unprovable.

## Pin verification

`git diff --stat a8380ff1 ce801eb3` touches only `.claude/plans/F-X290-design.md`, `F-X314-design.md`, `F-X317-design.md`, `.claude/reviews/F-X317-design-contract-pass-{1,2}.md` and `docs/hld/14-development-backlog.md`. The backlog change is two lines in the F-X317 entry at `:9420-9427`: the Depends on line and the body paragraph. The drafter's claim holds, and no product, test, HLD 04, HLD 10 or F-X316 backlog pin moved. F-X317's plan names only `oxml-*` and `rpptx*` files, so "shares no file or route with F-X316" holds.

## Pass 1 findings

| Finding | Closed | Verification |
|---|---|---|
| S1 | Yes | Q-S961-INT-28 option A is recorded at `F-X316-design.md:176` and `:336`, and the provisional ID is retired. See N1 for the tracked record |
| S2 | Yes | `:169-175` states the general rule: every refusal on the rename branches becomes reachable for a later record. The rule covers propagated errors such as `word_value_edits` at `field.rs:7292`, beyond the listed examples. `:6427` and `:6440` are observed in `f316e-proto-run3.log` (`embeds picture-part-name n=2`, `embeds chart-target n=2`) and return on the predecessor (`f316e-base-run3.log`) |
| S3 | Yes | All three sites verified at HEAD. `word_value_attributes` is at `field.rs:7017`, with `numId` callers at `:6934` and `:6969`. `word_value_edits` is at `:7465`. `add_attribute_value_edit` is at `:15123-15149`, called at `:15075` inside `collect_body_reference_edits` (`:15044`). The rerun list is A4 (c), A4 (d) and A6 (a), plus digest re-recording and M1 to M6. See N2 for the splice line |
| S4 | Yes | Three-record names are pinned at `:254`. M6 is verified. The diff is exactly the in-loop remap, the export differs from `proto` only there, and the log compiled from `m6inloop`. `region-bookmark-only n=3` gives `MailMerge1, 2, 5, 6, 9, 10` against the fixed `1, 2, 7, 8, 9, 10` (`f316b-proto-run1.log`). The two-record names agree, as the plan says |
| S5 | Yes | See the drawing id section below |
| S6 | Yes | A3 (b) is observed. The fixed run shows `rId1`, `rId2`, `rId3` to `chart1.xml`, `chart1-merge-1.xml` and `chart1-merge-2.xml`, with workbooks `Workbook1*.xlsx` matched by bytes to their own record. The predecessor shows every section on `rId1` and `chart1.xml`, workbook red. The fixture follows `staged_ids_keep_targets` (`integration_test.rs:30509-30525`) |
| S7 | Yes | The HLD 10 sentence at `:302` attaches after `10-bindings-spec.md:2809-2811`, as cited |
| N1 | Yes | `:51` labels the cause a hypothesis and notes that the flat path shares the clone |
| N2 | Yes | `:301` reads "receive distinct" |
| N3 | Yes | `:253`. `["red", "yellow", "green", "yellow"]` and the predecessor `["red", "yellow", "red", "yellow"]` match `f316-{proto,base}-run4.log` `F316 held` |
| N4 | Yes | `:292` says "RED in at least", and more legs are not a deviation |
| N5 | Yes | `:274` |

## New claims

- **Drawing id renumbering.** Verified.
  - `prepare_staged_package_in` (`document.rs:30605`) calls `canonicalize_drawing_ids` at `:30675` and `:30677`. That function takes `canonicalize_all_drawing_ids` whenever `unchanged_main_part()` is `None` (`:27945-27946`).
  - Authored slots are drawings with `raw_xml` `None` (`authored_drawing`, `:26904-26913`).
  - The occupied set is built at `:28582-28596` and is exactly as described. Each slot takes `reserve_u32` (`:28601`), which returns the maximum plus one (`:7047-7062`).
  - This predicts the fixed sequences `4, 3`, `6, 4, 5` and `6, 1, 4, 5` in `f316e-proto-run3.log`. The no-collision argument follows from the maximum-plus-one rule. The A8 (c) one-record parity follows because there is no other live id.
- **Rename refusals.** The fixtures in `probe_f316e.rs` match A7 (e) and (f), except for the comment placement (S1 below). The `picture-target` note is correct. `:6411-6430` iterates only the relationships of the copied part, and the relative marker `media/image1.png` does not contain the absolute old name that `:6432-6442` looks for. The log confirms the result.
- **By-source exhaustion refusals.** Present as cited: `document.rs:6700`, `field.rs:7237` and `field.rs:6334`. See N3.
- **Store ambiguity is not newly reachable.** Sound by source.
  - A fragment that holds two stores with one item id is refused on the fragment side before import (`content_control.rs:820-821`, "is ambiguous").
  - A colliding store is remapped to an id absent from both packages (`field.rs:6303-6339`). So records alone cannot give the destination a second store with one id, which is what `:6342` needs.
- **F-X314 overlap and rerun.** Correct and sufficient. The `&` style id reaching the splice on record 2 is a rationale for the rerun, not an acceptance claim. No F-X316 row depends on it.
- **HLD 10 and HLD 04 sentences.** Accurate against the observed behaviour. The HLD 04 addition at `:303` correctly supersedes "reuses the first validated package" (`04-opc-and-packaging.md:2139`) for rich section mode.

## Items the drafter calls unverified

None leaves an acceptance row unprovable.

- **Part-name, style-name and store-ID exhaustion.** No A-row asserts them. They are inventory only (N3).
- **Store ambiguity is template-only.** Verified by source above.
- **The `&` style splice on record 2.** Rerun rationale only, as above.
- **M6 error order.** Declared untested at `:271`. The M6 rejection rests on the three-record names, which are observed.
- **M1 to M5 predictions.** These are implementation-time mutants with "at least" wording. The pass 1 reasoning for M3 still holds.
- **A8 (d).** A GREEN-on-both control that is observed at the first predecessor run. All four non-internal refusal sites carry the same message (`field.rs:5950`, `:6039`, `:6232`, `:6384`). See N5.
- **A3 (b) rich leg, `Ok(3)` only.** The row claims only "returns three documents", so the evidence matches the claim.
- **Distinctness-only drawing id legs.** Distinctness is the promise. Exact ids would pin the canonicalization artefact. Under M1 the A5 template-held copy keeps its id in every section, so the A5 leg can discriminate.

## Findings

### Defects

None.

### Smells

**S1. The A7 (f) fixture text diverges from the probe and would make an ill-formed chart part.** `F-X316-design.md:255`. The row says `/word/charts/chart1.xml` "starts with `<!-- /word/embeddings/Workbook1.xlsx -->`". The probe inserts the comment after the XML declaration (`probes/probe_f316e.rs`, `text.find("?>")`). A comment before the declaration is not well-formed, and `oxml-chart` refuses a declaration that is not at the start (`crates/oxml-chart/src/lib.rs:828`, pinned by `fx246_legend_entrypoints_require_one_well_formed_xml_document` at `:18934`). A literal implementation could therefore change the one-record control and trip the plan's stop rule. Change the wording to "holds, directly after its XML declaration, `<!-- ... -->`".

### Nitpicks

**N1.** `F-X316-design.md:176`, `:336`. Q-S961-INT-28 is quoted only in the plan. `git grep INT-28 ce801eb3` finds no tracked record, while INT-26 and INT-27 are recorded in `docs/sprints/CURRENT_SPRINT.md:61` and `:284`. Record it with the approval commit.

**N2.** `F-X316-design.md:236`. The style rename splice is cited only at its F-X314 pin, `:7173`, which predates F-X298. At HEAD it is `field.rs:7505` (`replacement: new.as_bytes().to_vec()`). Add the HEAD line beside the other two sites.

**N3.** `F-X316-design.md:172`. The part-name and style-name loops count a `u64` ordinal (`document.rs:6681-6701`, `field.rs:7229-7238`). The store id search runs over `1_u64..` (`field.rs:6326`). None of them is reachable in practice. Say so, so that the class is not read as a testable promise.

**N4.** `F-X316-design.md:302`. The HLD 10 sentence names `/word/document.xml` in the fragment message. The importer formats the message with `{destination_owner}` (`field.rs:6463`), and note-owned relationships allocate under the note part. "For example" or "for a main-body relationship" would keep the HLD exact.

**N5.** `F-X316-design.md:256`. A8 (d) does not name the template field that receives the hyperlink fragment. A8 (a)'s template holds `Name` and `Picture`. Name the field, for example the `Body` template of A3 (b).
