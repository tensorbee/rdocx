# F-X310, design contract, pass 3

**Reviewed**: proposed revision 3 `/private/tmp/s961-f310-impl-1/PLAN_REVISION_3.md`, sha256 e8a4c927beb54cdbdfe3c74e2ec651e51d8edb03db4b29ff7d58368a4e1ccff0, against approved revision 2 at 6ed4f94e and HEAD 90905bb6. The worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x310-claude` is uncommitted at 90905bb6 with diff sha256 a58eeda0.
**Reviewer**: claude independent design reviewer
**Verdict**: 0 defects, 2 smells, 3 nitpicks

Scope: Q-S961-INT-06 as widened by Q-S961-INT-07. Body `Paragraph.add_run` and external `Paragraph.add_hyperlink` gain a character-only refusal where they accept and then fail at save. Routes that already refuse stay unchanged.

## Defects

None.

## Smells

### S1. "No input refused at Base changes class or message" is stronger than the stated order supports

`PLAN_REVISION_3.md:98` and `:132` say that no input Base refuses changes class or message for the appends. The plan's own order at `:129-130` puts the new refusal (step 6) before the publication refusals from `prepare_word_revision` (step 7). Base can refuse at those points: `ensure_word_authority` (`crates/rdocx-py/src/document.rs:11326`), the `ValueError` "checked XML owner has no current physical authority" (`:11403`), story and revision errors (`:11454-11464`, `:11604`, `:11639`), and the later `capture_prepared` and `bind_prepared` errors in `append_run` (`crates/rdocx-py/src/paragraph.rs:649-670`). An input with invalid text that also fails one of these now raises `XmlError` first. This is the same shape revision 2 declared for the setter's step 5 (`:121`).

The inventory (`/private/tmp/s961-f310-impl-1/logs/inventory-base.json`, 56 route and 35 order cells) found no Body append that refuses at publication. So the gap is wording, not an observed regression. Required: qualify `:98` and `:132` as "no input Base refuses before publication changes class or message". State that an input failing both steps 6 and 7 now raises the character refusal first, and record that the inventory found no such Body input.

### S2. The proposed HLD 14 text leaves two contradictions in the F-X310 entry

`PLAN_REVISION_3.md:228` retitles the entry and appends one sentence. The existing body at `docs/hld/14-development-backlog.md:9345` still says to refuse "before any candidate edit or revision, with the existing add_paragraph character message". The appends do neither:
- They refuse after the staged candidate edit and before the revision (`PLAN_REVISION_3.md:75`, `:96`).
- They use the new labels `run text` and `hyperlink text` (`:100`), not the `paragraph text` message.

The **Spec reference** line at `docs/hld/14-development-backlog.md:9341` also names only "10-bindings-spec.md Python paragraph text". Required: the added sentence should say the appends refuse before any revision, after their existing refusals, with their own labels. The spec reference should add the HLD 10 story links paragraph (`docs/hld/10-bindings-spec.md:1801-1803`).

## Nitpicks

### N1. The proposal is marked approved

`PLAN_REVISION_3.md:3` says `**Status**: approved`, while `:11` says "Revision 3 is a proposal until design review and INT approval". Set it to draft until the INT approves.

### N2. The third mutant's placement is unspecified, and one natural placement is vacuous

`PLAN_REVISION_3.md:217` lists "a check added to `append_internal_run`" and expects RED exactly in `append_internal`. In `append_internal_run`, Native `add_internal_hyperlink_at` runs at `crates/rdocx-py/src/paragraph.rs:541-543`, and its `append_internal_hyperlink_staged` (`crates/rdocx/src/document.rs:35629-35640`) already refuses invalid text. A mutant check placed after that call never fires, so it cannot be RED. Pin the mutant before the Native call, for example right after `location.native` at `:537-539`. The same applies to the C10 wording at `PLAN_REVISION_3.md:197`.

### N3. The commit line omits the required trailers

`PLAN_REVISION_3.md:254` names only the subject. `CLAUDE.md` requires `Tests,` and `Harness,` trailer lines, and the harness trailer should state that the harness is unchanged.

## External URL item

**Judgement: keep it apart from F-X310, as Q-S961-INT-08 recommends (`PLAN_REVISION_3.md:262`).** It is still a real HLD 04 violation (`docs/hld/04-opc-and-packaging.md:147-158` covers every relationship part) and should be registered.

The inventory confirms the defect. `"url invalid char, valid text"` and `"url invalid char, invalid text"` both return a `Run` on a direct body paragraph and fail at `to_bytes` in `/word/_rels/document.xml.rels` (`logs/inventory-base.json`, `order`).

Reasons it does not fit F-X310:
- **Different value.** Q-S961-INT-07 covers appended text. The URL is a relationship target, not run content, and it fails in a different part.
- **Different consumers.** The repair point is relationship-target admission, which several writers share:
  - `add_hyperlink_relationship` (`crates/rdocx/src/document.rs:43153`)
  - `add_hyperlink_relationship_to_story` (`:35937`)
  - `add_hyperlink_to_story` (`:35882`)
  - `set_hyperlink_url` (`:38970`)

  None of these is gated on the Body route, and `add_external_relationship_checked` (`:32064-32087`) has no character check. A Body-only binding check in `append_run` would leave the other writers open.
- **Native contract question.** `add_hyperlink_relationship` returns `String` and `.expect`s success (`:43159-43161`). A Native URL check there needs a new fallible path or an API decision, which is outside a binding-only character story.
- **Unknown route coverage.** The inventory exercised the URL only on a direct body paragraph. Cell and Related publication check `document.xml` content. Whether they refuse a bad URL in the rels part is unobserved.

When the separate defect is registered, its inventory should cover every route and every writer above. It can reuse the existing `"mail-merge external URI"` label convention for its message wording.

## Verified facts

- `append_run` is at `crates/rdocx-py/src/paragraph.rs:588-678` and is reached only from `add_run` (`:1054-1056`) and the external branch of `add_hyperlink` (`:1081`).
- `append_internal_run` (`:528-586`) is reached from `add_internal_hyperlink` (`:1093`) and the `#` branch of `add_hyperlink` (`:1079`). It resolves `location.native` (`:537-539`) before Native `add_internal_hyperlink_at` (`crates/rdocx/src/document.rs:35686`), so a two-level control paragraph raises the route error first, as the inventory shows.
- No other Python entry point appends a run or an external link to a paragraph. The only other `add_hyperlink*` binding is `Document.add_hyperlink_to_story` (`crates/rdocx-py/src/document.rs:16642`), which the plan correctly keeps unchanged.
- Base order in `append_run`:
  1. `validate` (`:595`), and before it `add_hyperlink`'s own `validate`, anchor and url checks (`:1067-1078`).
  2. The staged route read and relationship (`:599-618`).
  3. The candidate edit with Native `add_run` (`crates/rdocx/src/paragraph.rs:1068`, no check) or `add_hyperlink_with_tooltip` (`:1165-1195`, tooltip only, label `"hyperlink tooltip"` at `:1172`).
  4. `location.native` (`crates/rdocx-py/src/paragraph.rs:642-646`).
  5. `prepare_word_revision` (`:647-648`).

  Inserting the check between steps 4 and 5 keeps every earlier refusal first.
- Nothing before the proposed check is observable. Every edit targets the staging clone from `clone_for_staging` (`crates/rdocx/src/document.rs:26515`). That includes the relationship id reservation, because `identifiers` is cloned with plain owned `HashMap` fields (`:5832-5863`, reserved through `reserve_relationship_id_checked` at `:6392`). `document.inner`, the revisions and the handles change only at `commit_word_revision` and `install_inner` (`crates/rdocx-py/src/paragraph.rs:671-672`). The shared `main_body_scans` `Arc` is a cache and carries no semantic state.
- Labels: no existing `reject_non_xml_characters` label covers appended run or link text. `"run text"` and `"hyperlink text"` are new, and `"hyperlink text"` parallels the existing `"hyperlink tooltip"`. Internal links keep `"internal hyperlink"` (`crates/rdocx/src/document.rs:35637`).
- The inventory table at `PLAN_REVISION_3.md:34-43` matches `logs/inventory-base.json`. Its `routes`, `order` and `add_paragraph_message` sections are equal to those in `inventory-fixed.json`, and only `module` differs. Every "Accept then fail" cell is a Body direct or one-level control `add_run` or external `add_hyperlink`. Every Cell and Related append refuses with an OPC `PackageError` message. Every internal link with invalid text refuses with the `internal hyperlink` `XmlError`. Every two-level control call refuses with `RdocxError` "paragraph has no checked physical owner", for valid and invalid text alike.
- Readback evidence (`logs/readback-base-1.json`, `-2.json`) confirms that appends keep CR (`"a\rb"`) while the setter reads CR back as LF, and that the digests repeat across runs, as A2 and A8 state.
- A7 to A11 discriminate:
  - A7's exact `str()` rejects a single label for both appends and a missing check. The block-control leg rejects a direct-only check.
  - The held-run assertion rejects a refusal after commit, because a successful body `add_run` makes an earlier held run stale (`crates/rdocx-py/tests/test_core.py:15015-15068`).
  - A9's tooltip and two-level steps reject a check right after `validate`.
  - A10's exact-type `PackageError` rejects a route-wide check.
  - A11's exact `internal hyperlink` message rejects a check in `append_internal_run` once it is placed before the Native call (N2).
- The three mutants map to the legs the plan names: route-wide to `append_cell_related`, early to `append_order`, internal to `append_internal`, subject to N2.
- The wheels are built with `--profile dev` (`/private/tmp/s961-f310-impl-1/scripts/build_wheel.sh`), so the debug work counters that `test_repeated_add_run_does_not_reread_every_changed_piece` reads are present.
- The HLD 10 citations hold at 90905bb6: the `Paragraph.add_hyperlink` sentence is at `docs/hld/10-bindings-spec.md:1802-1803` and the internal link paragraph at `:4944`. The proposed HLD 10 append sentence (`PLAN_REVISION_3.md:227`) accurately states the labels, the one-based position, the order, the Cell and Related behaviour and the internal link behaviour.
- The worker diff a58eeda0 is uncommitted, so one labelled commit for revisions 2 and 3 together remains possible. The commit subject `F-X310, refuse non-XML characters in body paragraph text and run appends` fits the `F-XXX, short title` form.

## Not completed

- No build or test was run. Mutant and RED/GREEN outcomes are the plan's expectations, not observed by this review.
- A Related handle that addresses a direct body paragraph, rather than the inventory's cell fixture, was not exercised. `edit_story_paragraph` routes it through the same checked `replace_story_content` (`crates/rdocx/src/document.rs:38881-38899`), so it is expected to refuse like the Related row.
- Whether Cell and Related routes refuse an external URL holding U+0001 was not observed (see the URL item).
