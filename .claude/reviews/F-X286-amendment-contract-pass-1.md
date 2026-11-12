# F-X286 amendment, contract, pass 1

**Reviewed**: `/private/tmp/s961-f286-amendment-1/PLAN_AMENDMENT.md`, SHA256
`deb89978ff28025aa40e29a98387d695bfe71a768d13df0ab0d44f5f67d60cb6`, against
base plan `.claude/plans/F-X286-design.md` SHA256 `f40836f2` (canonical and
claude worker copies byte equal), current source at HEAD 90905bb6 (no `crates/`
change since 0d3b0698), held `PRIVATE.patch` `3acda926`, investigation
`EXPORT_FULL.diff` `5468fd3c`, `SUMMARY.json`, `REPORT.md`, probe
`FINDINGS.txt`, controller `owned_controller.py` `3ce19089` and
`.claude/plans/F-X298-design.md`.

**Reviewer**: claude independent design reviewer

**Verdict**: Changes required. Not approvable as drafted. Five defects. The
G1 and G2 mechanisms are sound in principle and faithful to Q-S961-INT-05. The
G1 placement is correct. The INT-03 site list is closed. The INT-04 change is
not yet safe to adopt because its own precondition is open and its reader list
is incomplete. Three acceptance rows claim rejections their named scenarios
cannot discriminate. The comparator addition in A286-8 contradicts A286-10.
The supersession list misses plan and F-X298 text that the reclassifications
contradict.

## Defects

### D1. The INT-04 precondition is an answerable source fact, left open with an incomplete reader list

`PLAN_AMENDMENT.md:255-265` defers classifying the raw main part readers to
implementation review. `PLAN_AMENDMENT.md:240-253` already asserts that the
split "hides no real difference". That assertion rests on the open
precondition. `.claude/commands/design.md:65-69` requires answerable factual
questions to be resolved from primary sources before approval. The user
decision Q-S961-INT-04 declares the superseded main part non-semantic. Whether
any reader makes it semantic is a fact the amendment must establish before
approval, not after.

The 16 listed lines are correct as a grep for
`self.package.get_part(&self.doc_part_name)`. They are not a behavioural
inventory. Readers the list misses, in current
`crates/rdocx/src/document.rs`:

- `31782`, `get_part_shared(&self.doc_part_name)`.
- `LocalCellSource::classified` `8131-8135` and `LocalCellSource::applies`
  `8149-8153`, reached from `17658`, `29060` and `31791`. These key the Native
  direct-cell eligibility on pointer identity of the raw main part, and gate
  `direct_body_table_cell_candidate` `41691-41697` and
  `commit_direct_body_table` `41722-41726`. After a Normal direct commit the
  stale part keeps that eligibility alive. After a checked commit it does not.
- `kept_main_part` `31805-31811` is listed once, but its ten callers branch on
  it (`26863`, `27163`, `27183`, `27350`, `30136`, `30307`, `31573`, `35444`,
  `37180`, `37362`). The comment at `26861-26862` says "Namespace owners follow
  the opened part bytes after that model changes", which is exactly the
  post-commit state INT-04 assumes nobody reads.
- Candidate readers `35919-35920`, `39497`, `39541`, `40847`, `54776`, whose
  candidate is a clone that carries the stale part.
- Readers parameterised by a part name that can be the main part, for example
  `40383` (`source.part_name`) and `51705` (`story.part_name`).

The cited boundary is also wrong. See N1.

Required before approval: classify every reader family by behaviour as
(a), (b) or (c). Add an acceptance leg that, after a direct cell commit, runs
the reachable families through public routes in Normal against LocalCell and
in Normal against BindingPieces. Suitable routes are a second direct cell edit,
a Related edit, an operation reaching
`opaque_relationship_ids_from_serialized_story` `26853`, `part_xml`, a no-op
`saves_as` publication, and a clone and reopen. Any (c) reader keeps the
current failure, as the amendment already says.

### D2. Adding the publisher-branch counter to `paired_boundaries` contradicts A286-10 and section 7

`PLAN_AMENDMENT.md:335` and `:342-343` add `local_results_success_decline` to
`paired_boundaries`, which the controller compares wholesale at
`owned_controller.py:222`. In the companion, the `cache-only-negative`
candidate leg clears Normal's blocks (`EXPORT_FULL.diff` 979-984) and every
reference leg clears them too (`EXPORT_FULL.diff` 985-989). Normal therefore
records `[0, 1]` there, while BindingPieces with G1 and G2 commits `[1, 0]`.
`PLAN_AMENDMENT.md:337` claims `cache-only-negative` stays GREEN, and section 7
(`PLAN_AMENDMENT.md:345-357`) treats a cache-only branch difference with equal
consequences as admissible. Both claims fail as the comparator is described.

The amendment also does not say which leg the counter records. Recording the
reference leg would make Normal decline in every scenario.

Adding the branch is a tightening, not a relaxation, so it does not exceed the
user decisions. It must be scoped, though. Compare the counter only on the
candidate legs of `ordinary`, `direct-fact-change` and `changed-context`.
Record it for `cache-only-negative` as disclosed. State in section 1 that this
is a new compared observation under the plan line 265 authority.

### D3. A286-8 and A286-9 claim rejections their scenarios cannot discriminate

- A286-8, "placing G1 after the fallible `after` read"
  (`PLAN_AMENDMENT.md:335`). In `direct-fact-change`, `word_block_owners(after)`
  returns `Ok(Some)`. `SUMMARY.json` `item4_shading_direct-fact-change`
  `BindingPieces-flags7` shows the late prototype placement already producing
  the GREEN decline and success. Both placements give identical outcomes. The
  amendment admits at `PLAN_AMENDMENT.md:204-207` that first-error placement
  is unexecuted. The row needs a leg with a real fact change and an `after`
  read that returns `Err`. If no such `Err` is reachable, the row must prove
  that and drop the claim.
- A286-9, "comparing with `read_facts_compatible`" (`PLAN_AMENDMENT.md:336`).
  `inputs/p1-table-context.docx` only adds `xmlns:z="urn:unused-foreign"` to
  the root. That changes the length of `root[2]`, so `read_facts_compatible`
  (`crates/rdocx/src/document.rs:1921-1933`) also returns false and also
  declines. A discriminating leg needs a reordered declaration context that
  is compatible but not equal.
- A286-9, "writing the field at splice or `to_bytes`". The scenario replaces
  `inner` directly (`EXPORT_FULL.diff` 977-978), with no splice or `to_bytes`
  before the edit. The fix is a leg that runs a normalising `to_bytes`
  (`crates/rdocx/src/document.rs:29576-29578`), and one that runs a body splice
  (`crates/rdocx-py/src/document.rs:7269`), before the cell edit.

`.claude/commands/design.md` and CLAUDE.md require discriminating state and
mode tests. A rejection claim without a discriminating leg is not acceptance.

### D4. The supersession scope misses contradicted plan text and F-X298 line 32

`PLAN_AMENDMENT.md:51` says nothing else is superseded. These still contradict
the amendment:

- Plan line 315, LocalCell row: "The established checked editor retains same
  callbacks". INT-03 reclassifies exactly the LocalCell callback count.
- Plan lines 623-626: "Body/Cell paragraph routes, Cell property and Cell.text
  ... raw/model/31-field 30-mandatory/Field/source/error/callback/held ...
  comparisons remain required before whole LocalCell qualification". The
  "raw" and "callback" terms there apply to the very routes that sections 4
  and 5 reclassify.
- Plan line 221 says beyond its first sentence that the helper "allocates only
  a vector of static mismatch names" and that "Complete ZIP/member comparison
  ... not this field helper's scope". Section 4 (`PLAN_AMENDMENT.md:233-238`)
  puts `staged_output_package` and `zip_entries()` inside that helper. The
  `PLAN_AMENDMENT.md:43` row supersedes only the `package.parts` split. It
  should also run that staging under the existing `without_staging_work`, so
  companion staging counters stay unperturbed.
- F-X298 plan line 32 says "Moving an optional custody certificate/model
  alignment root to mandatory storage is not omission". It also requires the
  final overlay to preserve "the exact Normal/Omit31-state, output, callback,
  scope and first-error contract". Section 8 (`PLAN_AMENDMENT.md:380-384`)
  addresses only the recomputation clause. G2 moves the optional
  `WordPieces.context` into mandatory storage, and INT-03 changes what
  "callback" means. INT-05 and INT-03 authorise both and are not reopened here.
  The cross-plan text must still be reconciled, either with a matching note in
  the F-X298 plan or with an explicit statement that the decisions govern
  those two clauses. Because the reading of an approved F-X298 contract
  changes, `.claude/commands/design.md:158-161` requires naming the F-X298
  worker and requiring its acknowledgment, not only the F-X286 worker's
  (`PLAN_AMENDMENT.md:410-412`).

### D5. The main part key excluded by `package.parts.other` is not defined

`PLAN_AMENDMENT.md:228-232` excludes "the main document part". Raw
`package.parts` keys are not guaranteed to equal `doc_part_name`.
`OpcPackage::get_part` resolves through `deterministic_part_key`
(`crates/oxml-opc/src/package.rs:1175-1184`), and `LocalCellSource::classified`
recovers the stored key by pointer (`crates/rdocx/src/document.rs:8131-8135`).
A286-7 mandates a duplicate-part fixture where case-equivalent keys coexist.

Excluding every case-equivalent key would hide a real difference in a
duplicate, which is wider than Q-S961-INT-04 allows. Excluding only the literal
`doc_part_name` string would compare the main part raw again whenever the
spelling differs. Name the rule: exclude exactly the key
`deterministic_part_key` selects for `doc_part_name` on each side. Require the
two selected keys to be equal. Compare every other key exactly, case-equivalent
duplicates included.

## Smells

### S1. The classifier derives `n` for two of its three sites, so `n - d == 1` cannot fail there

`PLAN_AMENDMENT.md:279` and `:281` set `n = d + 1` for Paragraph.text and
Cell.text instead of counting invocations. The replay closures also have their
own construction sites, distinct from the listed direct closures: Paragraph.text
replays at `crates/rdocx-py/src/paragraph.rs:983`, and Cell.text replays in the
checked path of `table.rs`. A second replay would go unseen.

INT-03 makes any pure binding recomputation disclosed work, so this hides no
user-code difference. The bullets at `PLAN_AMENDMENT.md:292-294` still
overclaim. Either count at both construction sites, which edits `paragraph.rs`
and `table.rs` and conflicts with plan line 145, or say that `n` is derived
for these sites and drop the "exactly one final invocation" check for them.
The Cell property site is measured and consistent: with reuse, `n = 1` and
`d = 0` (`crates/rdocx-py/src/table.rs:2113-2125`).

### S2. The Normal-side debug G1 check can perturb pinned Normal work counters

`PLAN_AMENDMENT.md:209-211` evaluates G1 in Normal under
`cfg(any(test, debug_assertions))`. A G1 that mirrors the walk at
`crates/rdocx-py/src/document.rs:11940-11956` calls `note_visited_owner_record`
(`114-119`, read by `_word_splice_work` `192-196`). If it computes a fresh
`before`, it also runs `body_item_owners`. Python tests pin Normal piece reads
and whole-body work (`crates/rdocx-py/tests/test_core.py:14771-14772`,
`15084`). The amendment should say that Normal's check runs inside the existing
`guarded` helper (`document.rs:86-96`). It should also say which `before`
Normal uses: the cached `piece.owners`, which equals the fresh value once
`aligned_block` and the context guard pass, or a fresh read.

### S3. The A286-12 LocalCell binding leg and the classifier record shape are unspecified

`memory_binding_admission_case` runs only under Normal and BindingPieces
(`EXPORT_FULL.diff` 1114 and 1119). The controller compares only BindingPieces
with Normal (`owned_controller.py:220-222`). The U+0001 row that compares Normal
`n=2` with LocalCell `n=1` (`PLAN_AMENDMENT.md:318-320`, `:339`) has no named
invocation or comparison. The wrong implementation "keyed on the Native
function rather than the closure site" can be rejected only if classifier
records carry both a construction site and a Native function. That record
shape is not defined.

### S4. A286-11 does not discriminate "excluding any non-main part"

`PLAN_AMENDMENT.md:338` has no leg where a non-main raw part differs while the
save output stays equal. Any non-main difference that changes the output is
caught by `package.save_equivalent` alone. So an implementation that dropped
the raw non-main check entirely would still pass. Add such a leg or narrow the
claim.

## Nitpicks

- N1. `PLAN_AMENDMENT.md:257-258`, "before the test module at 56594". Line
  56594 is a `#[cfg(test)]` helper (`deobfuscate_odttf`). `mod tests` begins at
  56835, and 56627 to 56832 are product functions. None of them reads the main
  part, so the miss is cosmetic.
- N2. `PLAN_AMENDMENT.md:209`, "G1 runs only under BindingPieces omission".
  The held predicate `memory_omits(MemoryPolicy::BindingPieces)` is also true
  under PythonAll (`PRIVATE.patch` lines 317 and 353). Say "whenever binding
  pieces are omitted".
- N3. `PLAN_AMENDMENT.md:83`, "five namespace pair vectors". `root[1]` is
  `root_attributes`, not a namespace vector
  (`crates/rdocx/src/document.rs:38034-38040`).
- N4. The overlay line citations (`EXPORT_FULL.diff` 555, 580, 941-1110,
  3298-3628, 7817-7943) point at the investigator's probe export, which adds
  instrumentation the held patch lacks. For example, `FX297_CELL_LOCAL_RESULTS`
  appears 0 times in `PRIVATE.patch` `3acda926` and 7 times in the export.
  Label them as diagnostic export lines.
- N5. Normal's block-count guard (`crates/rdocx-py/src/document.rs:11792`) is
  not mapped explicitly. Under omission, the mandatory indexes are kept by the
  same publishers, so a mismatch arises only from the cache resets already
  listed. One sentence would close it.
- N6. `PLAN_AMENDMENT.md:157-160`. The reverse G2 case needs an `assemble`
  success followed by a later bail-out. A document that bails from authority
  install keeps `context` `None` through `validate_word_facts`
  (`crates/rdocx-py/src/document.rs:8463`) and every later `self.clone()`, so
  Normal always declines there. That strengthens "theoretical".

## Verified facts

- Every current source line the amendment cites for G1 and G2 matches HEAD.
  This covers context guard 11791, `aligned_block` 11799, the infallible
  `Ok(false)` guards 11799 to 11887, `pending_block` 11889,
  `word_block_owners(after)` with `?` at 11895-11899, placement 11920-11938,
  the walk 11940-11974, the key 11976-11986, the join 11987 onward,
  `commit_word_revision` 11636-11645, `install_inner` 11647-11655,
  `from_document` 12509-12535, `ensure_word_authority` 12537-12583 with its
  last fallible step at 12565-12568, the splice contract 5805-5809, the reset
  at 5819-5822, the `assemble` bail-outs at 5647 and 5656, `WordReadFacts`
  4468-4470, `PropertyOwnerKey` 8023, `BodyItemContext` 1880-1885, and
  `body_item_context` 38031-38043.
- The set-point counts are exact. There are 88 product `install_inner` calls
  and 84 product `commit_word_revision` calls. Each commit is followed by its
  `install_inner` on the next line. The four installs without a commit
  (document.rs 10765, 12314, 13009 and table.rs 788) all reset Normal's pieces
  to default and fall under the disclosed "install with no pending pieces"
  case. No product code sets `snapshot_scope` back to `None`. Direct
  `self.inner` replacement outside `install_inner` occurs only in tests.
- Q2: G2 is never stricter than Normal on any reachable path I found. The only
  reverse case is the `assemble` bail-out after an earlier success (N6). The
  debug implication assertion is adequate for that residue.
- Q3: placing G1 after 11887 and before 11889 keeps Normal's outcome on every
  G1 decline. All intermediate guards are side-effect-free `Ok(false)`, and
  `pending_candidate` is untouched. On F-X298 line 32, I agree with the
  author. G1 checks fresh facts against mandatory published `read_facts`, does
  not assume equality and only adds declines. The fresh-`before` recomputation
  it builds on was already approved at plan line 259. The other clauses of
  line 32 are D4.
- Q1, INT-03 site list: there are exactly three binding call sites of
  `direct_body_table_cell_candidate` (document.rs 11724, table.rs 2087 and
  2598). All five cell property closures (table.rs 2736-2833) and both text
  closures call no Python object.
- Q5: `WordReadFacts` is a private enum in rdocx-py. Moving `PartialEq, Eq` to
  an unconditional derive inside the private overlay does not change the
  public or release surface of ordinary shipping source, and does not change
  layout. It is acceptable.
- The HLD impact stays inside the existing list (plan lines 100-103). The hash
  harness is expected unchanged because no shipping source changes.
- The F-X298 facts in section 8 match the F-X298 plan: `Vec<Arc<BodyContent>>`
  under Q07 (line 27), six prepared-splice paths (line 341), and the minimum
  matching index in collision buckets (line 368).
- The overlay anchors in `EXPORT_FULL.diff` (555, 580, 941, 975-978, 3298,
  3525, 3628, 7817) and controller line 222 match. Investigation rows confirm
  the RED and prototype GREEN for direct-fact-change and changed-context, and
  the 864 against 878 split with equal saved bytes.

## Not completed

- No build or test was run, so G1, G2 and the classifier remain unexecuted by
  this review.
- I did not classify the main part readers myself. D1 identifies the gaps but
  does not supply the inventory.
- The 88 install sites were checked by count and adjacency. I did not
  establish semantically that each installs the same candidate it prepared.
- Installed-wheel behaviour, PythonAll, NativeAll and the current HLD prose
  were not examined.
