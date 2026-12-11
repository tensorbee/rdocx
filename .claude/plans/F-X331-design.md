# F-X331, Keep references from outside a template range resolving to its repeated bookmarks

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X329
**Test gate**: regression

Draft revision 4 of 2026-11-14, written under `/design F-X331 --draft` for the claude INT. It answers design contract pass 3 (`DESIGN/F-X331-design-contract-pass-3.md`, sha256 6934528c, 1 defect, 0 smells, 3 nitpicks) and the INT's rulings on it. Revision 3 is kept as `DESIGN/F-X331-design.rev3.md` (sha256 0dcf7c9e) with its pass 2 finding table, revision 2 as `F-X331-design.rev2.md` (1ce3ea33) and revision 1 as `F-X331-design.rev1.md` (c23f8146). The story is `docs/hld/14-development-backlog.md:9560-9568`, moved into S96.1 under Q-S961-INT-41. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f331-f333-design-1/`, `DESIGN/r4/` holds the revision 4 runs and `DESIGN/r3/` the revision 3 runs, `F329/` is `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1/`, and `W329/` is the F-X329 worker's custody folder `~/rdocx-temp-custody-20261112/s961-f329-impl-1/`, all read only.

| Finding | Where answered | How |
|---|---|---|
| D1 | Approach 3, the reference inventory, A17, A18, C10, C11 | `HYPERLINK \l` is followed only when the field has no target argument, so `HYPERLINK "appendix.docx" \l "Loop"` (HX) and `HYPERLINK "C:\library\Loop.docx" \l "Loop"` (HX2) are unchanged in every copy. Every switch is found as a whole unquoted word of the tokenized instruction, never by substring, so `HYPERLINK \o "C:\library\Loop" \l "Loop"` (HX3) renames the anchor and leaves the tooltip alone. M7 follows a link with a target and M8 finds the switch by substring, and each is RED on its legs. F-X333 revision 4 was rejected after separate D2 and D3 credit failures. F-X353 owns their provider repair before F-X333 adoption |
| Nitpick 1 | Dependency readiness | F-X329 is done, integrated at 615790ca |
| Nitpick 2 | The reference inventory | `w:ffData/w:name` is a row: not followed, a definition. A form field in a range refuses on both trees today (FF), which the INT registered as a new story, so no leg pins a rename |
| Nitpick 3 | Pins, Design runs | Revision 3's runs used `git archive 1b576202` with the F-X329 worker diff, byte-equal in every crate file to 9eeeec64, and the reviewer found the probe output identical to an export of 9eeeec64. Revision 4's runs use an export of canonical 58eadbe0 directly |
| Outside, FF | Findings outside scope | Registered by the INT as a new story, not this one's |

**Pins, by content.** Canonical `sprint/s96.1` at 58eadbe0, which changed no crate file since 9eeeec64 (`git diff --stat 9eeeec64 58eadbe0 -- crates` is empty). 9eeeec64 integrates F-X329 at 615790ca and completes its local provider checkpoint: `crates/rdocx/src/field.rs` 1a57d36f, `template.rs` 614b5f96, `document.rs` 5b8af2cb, `crates/rdocx/tests/integration_test.rs` a7e7bc87, `crates/rdocx-oxml/src/text.rs` 893dc32e and `document.rs` 27d5427f (`DESIGN/r4/logs/base-shas.txt` is written by the chain). That is the predecessor, and line numbers below are in it unless they name the prototype. Revision 3's runs used `git archive 1b576202` with F-X329's pass 3 worker diff, which is byte-equal in every crate file to 9eeeec64, so those runs are equivalent to an export of 9eeeec64, and the pass 3 reviewer confirmed the probe output identical. Revision 4 changes `DESIGN/r3/proto/f331r3-apply.py` by nothing and adds `DESIGN/r4/proto/f331r4-apply.py`, applied after it.

**Design runs.** Each tree is a `git archive 58eadbe0` export with its own `CARGO_TARGET_DIR` under `/private/tmp/s961-f331-333-r4-*`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, the pinned oracle bin first on `PATH`: `base` (F-X329 alone), `i331` (with this story) and `comp` (this story, then F-X333). Sources are `rustfmt`ed after the scripts, and the files are in `DESIGN/r4/proto/i331/` and `comp/`. The probe is `DESIGN/r4/probes/fx331_333_probe_r4.rs`, revision 3's 98 legs and four PD legs plus 24 new ones, 126 in all, compared by `DESIGN/probes/legdiff.py`. On the 102 legs revision 3 had, `base`, `i331` and `comp` equal revision 3's `impl`, `i331` and `comp` logs with their `-pd.log`, so every revision 3 result stands. The chain is `DESIGN/r4/probes/r4_chain.sh`. The scratch was removed with `rm -r` after the runs (`DESIGN/r4/logs/cleanup.txt`). The prototypes are evidence only.

**Outcome.** The first copy of a template range keeps each bookmark name the range defines. References from outside the range then resolve to the first copy, every reference inside a later copy follows that copy's fresh name, and later copies keep fresh `MailMergeN` names. This is the rule Word applies to copied bookmarked content within one document, and the rule rdocx already applies to rich mail merge sections.

## Problem

As revision 1. A versioned or legacy `{% for %}` range is expanded by importing one copy per item through `Document::template_import_repeated_blocks` (`document.rs:53257`), called from the repeat arm of `replay_program_blocks` (`template.rs:2028-2045`). Every import renames every bookmark name in the copy through `remap_fragment_xml_identities` (`field.rs:14773-14818`) and `BodyIdentityState::allocate_name` (`field.rs:14717-14727`). The range is replaced by its copies, so no bookmark keeps the template's name, and every reference outside the range dangles. Inside the range, only `REF`, `PAGEREF` and anchors follow their copy, because the reference collector `reference_field_name` (`field.rs:15055`) and its patcher `remap_reference_instruction` (`:15701`) know only those, so a `NOTEREF`, `HYPERLINK \l` or `GOTOBUTTON` in any copy dangles too.

Observed on the predecessor, F-X329's pass 3 worker tree (`DESIGN/r3/logs/impl-probe.log`, equal to revision 2's r5 predecessor `DESIGN/r2/logs/pred-probe.log` on every shared leg except the two `loop-only` legs, whose superseded template header the worker removes), data `{"items": ["one", "two"]}` unless named:

| Leg | Template | Predecessor |
|---|---|---|
| O1 | Range bookmark `Loop` with a section break, a header naming `REF Loop \h` and an anchor, named by the range's section and the final section | Marks `MailMerge1=[one]`, `MailMerge2=[two]`. Two header copies resolve, the final section's `REF Loop` is `KeepStored` |
| O2 | `REF Loop \h`, `PAGEREF Loop \h` and an anchor before and after the range, three routes, 0, 1 and 3 items | Every outside reference dangles |
| O3 | O2 plus a REF and anchor to `Loop` inside the range | Inside references follow each copy, outside ones dangle |
| E3 | `NOTEREF Loop \h`, `HYPERLINK \l Loop`, `HYPERLINK \l "Loop"`, `GOTOBUTTON Loop press` and `REF Loop \h`, inside the range and after it | Only the inside REF follows its copy. Every other inside reference and every outside one dangles |
| O4, O5, O6 | Nested ranges, a row range, two sibling ranges, REFs after them | All dangle |
| E6, E7, E8 | A header-owner range defining `HB`, a TOC with `\h` before a range whose heading defines `_Toc1`, a note-owner range defining `NB`, each referenced from the body | `REF HB` and `REF NB` are `KeepStored`, the TOC anchor and its `PAGEREF _Toc1` dangle |
| O7 | Malformed: `Loop` defined outside and inside the range | The outside one keeps `Loop` |
| O10 | `mail_merge_sections_rich`, two records | `Loop=[body]`, `MailMerge1=[body]`, the shared header resolves to the first record |

## What Word does, and the decision

As revision 1. Microsoft: "If you copy all or part of a bookmarked block of text or an image to another location in the same document, the bookmark remains with that original item and the copy is not marked" (Microsoft Support, "Troubleshoot bookmarks", read on 2026-11-13). A range expansion replaces the original with its copies, and the first copy stands where the original stood. rdocx already gives rich merge's first record the template's names (`docs/hld/04-opc-and-packaging.md:2200-2202`, O10).

**Decision: the first copy of a range keeps each bookmark name the range defines, and later copies are renamed as today.** References outside the range resolve to the first copy. References inside a copy follow that copy, for every reference kind in the inventory of Approach 3. Names stay unique.

The rule applies only to names the template defines exactly once (O7). A range with no items removes its bookmark. When the first imported copy drops the bookmark, through an empty nested range or a false condition, the name is lost and outside references dangle as on the predecessor (A5, Q-F331-2, accepted by the user).

### Native Word check, informative

No new user step. Item 9 of the F-X322 session list is F-X329's W2 (F-X329 A18, where the session's label "F-X329 A11 W2" is stale): the user copies the bookmarked `item` paragraph and pastes the copy in the same document. Its output records the body bookmarks and the header REF result, this plan's A11. `DESIGN/word-fixtures/F-X331-word-step-draft.md` specifies one added fact, the paragraph index of each body bookmark, with the regex fixed so a self-closing paragraph is matched first. The INT routes it to the F-X320 drafter, who folds it into `extras.py`. A11 is pending and non-gating.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, lines 2196 to 2205, rich mail merge section mode.
- `docs/hld/04-opc-and-packaging.md`, lines 2210 to 2215, the versioned template expansion paragraph that F-X329 extends.
- `docs/hld/10-bindings-spec.md`, lines 2911 to 2936, template grammar and owners.
- `docs/hld/14-development-backlog.md`, F-X331, lines 9560 to 9568.

## Approach

Three files change, the ones F-X329 changes. The prototype applies `DESIGN/r3/proto/f331r3-apply.py` and then `DESIGN/r4/proto/f331r4-apply.py` to the predecessor, then `rustfmt`, giving `DESIGN/r4/proto/i331/field.rs`, `template.rs` and `document.rs` (sha256 in `DESIGN/r4/logs/r4-proto-and-mutant-shas.txt`). The product code is revision 2's with revision 4's switch-slot reader (Approach 3) and its unit test. No public item changes.

### 1. The identity state knows which names the template defines once

As revision 1. `BodyIdentityState` (`field.rs:14643`) gains the private `template_names` and `kept_names` sets, empty for every non-template caller, and `for_template(document: &Document) -> Result<Self>`, `keep_first_copy_names(&mut self, selected: &[u8]) -> Result<()>` and `clear_kept_names(&mut self)`. `for_template` counts bookmark definitions over the main model and every other package part, skipping the stale stored main part (M3). `remap_fragment_xml_identities` keeps a name it finds in `kept_names` and allocates otherwise. A kept name is already in `used_names`, so no allocation repeats it.

### 2. The repeat loop marks the first copy

As revision 1. The repeat arm sets `first_copy` before `for copy in copies` and passes `std::mem::take(&mut first_copy)` to `template_import_repeated_blocks` as a new `first_copy: bool` after `selected`. Empty copies are skipped before the import. The unit test at `template.rs:5446` passes `true`. `template_import_repeated_blocks` builds F-X329's state with `for_template`, calls `keep_first_copy_names` with the selection's own bytes before any table-row join, and clears the kept names after the import. F-X329's local `first_copy` (`document.rs:53322`) is renamed `first_story`.

### 3. Every reference kind follows its copy

`reference_field_name` (`field.rs:15055`) and `remap_reference_instruction` (`:15701`) read one table:

```rust
/// The field kinds whose instruction names a bookmark, and where: `None` for
/// the first argument, or the switch whose argument it is.
fn reference_field_slot(name: &str) -> Option<Option<&'static str>> {
    match name {
        "REF" | "PAGEREF" | "NOTEREF" | "GOTOBUTTON" => Some(None),
        "HYPERLINK" => Some(Some("l")),
        "TOC" | "INDEX" => Some(Some("b")),
        "XE" => Some(Some("r")),
        _ => None,
    }
}
```

A first-argument slot reads the parser's first argument, as before. A switch slot is read from the instruction's words, not the parser and not a substring search, because the parser gives an unknown switch an argument only when the next token is quoted (`rdocx-oxml/src/text.rs:31381-31395`) and a substring search for `\l` matches inside a quoted path:

```rust
/// Where the bookmark name of a switch-slot reference field stands: the word
/// after its switch, the switch matched as a whole unquoted word. A HYPERLINK
/// whose first argument is a target names a bookmark in that target, not in
/// this document, so it has no slot.
fn reference_switch_slot(instruction: &str, name: &str, switch: &str) -> Option<Range<usize>>
```

`instruction_words` splits the instruction at whitespace outside quotes and gives each word's byte range without its quotes and whether it was quoted. A switch is an unquoted word starting with a backslash, so a quoted UNC path such as `"\\server\x"` is a target, not a switch. `reference_field_name` and `remap_reference_instruction` both read the slot this way, and the patcher replaces exactly the slot's bytes. The unit test `reference_switches_are_whole_words_and_a_hyperlink_target_is_not_followed` in the `mod tests` of `field.rs` pins HX, HX2, HX3, an unquoted `\l` and a `TOC \b` after a quoted `\o` argument.

**Reference inventory.** Every way a WordprocessingML part names a bookmark, and its disposition:

| Reference | Followed per copy | Notes |
|---|---|---|
| `w:hyperlink/@w:anchor` | Yes, as before | |
| `REF`, `PAGEREF` first argument | Yes, as before | Includes nested REF codes inside `IF` and `=` fields, which are separate fields |
| `NOTEREF`, `GOTOBUTTON` first argument | Yes, new | E3 |
| `HYPERLINK \l` argument, quoted or not, when the field has no target argument | Yes, new | E3, HX3 |
| `HYPERLINK` with a target argument and `\l` | No | The `\l` names a bookmark in the target document (HX, HX2) |
| `w:hyperlink/@w:anchor` beside an `r:id`, a fragment in an external target | Yes, as before | Renamed since before this story, by the same collector. Recorded, not changed here. F-X348 owns the repair (Q-F331-4) |
| `TOC \b`, `INDEX \b`, `XE \r` argument | Yes, new | A bookmark that scopes a TOC or index, or carries an index page range |
| A bare bookmark name as a field, `{ Loop }`, and a bookmark name as an operand of `=` or `IF` | No | The first word is not a reserved kind and an operand is an expression token, so a name cannot be told from a function or a literal without evaluating the field. Recorded, not renamed |
| `SET` and `ASK` first argument | No | They define a bookmark of their own rather than reference one, so renaming them would need treating them as definitions. Out of scope |
| `w:ffData/w:name` | No, a definition | The legacy form field's name, which Word ties to the field's bookmark. It names, it does not reference. A form field inside a range refuses on both trees today (FF), a new story the INT registered |

The same collector feeds F-X329's copy predicate and rich merge's identity remap (`field.rs:15624`, `:15651`), so both now also follow the new kinds. Rich merge's records after the first therefore rename every kind of the inventory to their own names, in their bodies as well as in the header and footer parts, notes and comments they import, as they already did for `REF`. This is intended (the INT's ruling on pass 2 S3) and pinned by K2-rich-merge-noteref in A9. The whole binaries show no other change (Test plan).

Later fresh names shift down by the number of names kept so far in the render. In O6 the second range's later copy is `MailMerge2`, where the predecessor wrote `MailMerge4`.

### 4. A kept name makes no header a copy

F-X329 copies a relationship-free header or footer when it references a name the copies rename (`field.rs:6462-6478`). The kept names rename nothing in the first copy, so `renamed_names` now drops them:

```rust
// The first copy keeps its names, so they rename nothing in it.
names.retain(|name| !identity_state.kept_names.contains(name));
```

The first copy's section then names the template header, which already references the kept name, and only later copies get header copies. A one-item range publishes no header copy (A13). A header with a relationship, a picture header for example, is copied for every copy as before by F-X318's leaf rule, so its first copy is `header1-merge-1.xml` referencing `Loop` (F-X329 rows below).

### What does not change

Rich mail merge, region rows, `import_fragment`, building blocks and native `insert_document` build their state with `from_documents`, whose `template_names` is empty, so they keep every rename (O10). Content controls and drawing ids are unchanged.

### Semver

`rdocx` 0.17.0 gains no public item and changes no signature. Rendered output changes in the first copy's bookmark names, the later copies' fresh names, the references that follow them, the reference kinds of Approach 3, and one fewer header copy per range. Patch level.

## F-X329 rows this story changes

F-X329's test `template_range_copies_get_their_own_header_and_references` reduces each of its 70 legs to one string and prints it before its single `assert_eq!`. On the worker tree (`impl`) it passes. With this story (`i331`) 44 legs change and the test fails on exactly those (`DESIGN/r3/logs/fx329-worker-rows.txt` holds both strings for every changed leg). The implementer of whichever story lands second re-derives the changed legs on the integrated F-X329 the same way and rewrites only legs whose string changed. The table summarizes the 44, each count, mark list and section mapping exact.

| F-X329 legs | Old (F-X329 alone) | New (with this story) |
|---|---|---|
| P14 picture v1 2, legacy 2 | Count 2. Marks `MailMerge1`, `MailMerge2`. Sections 0 and 1 name `header1-merge-1.xml` and `-2.xml` (`MailMerge1 own`, `MailMerge2 own`), section 2 `header1.xml` with `Loop dangling` | Count 2. Marks `Loop`, `MailMerge1`. Section 0 `header1-merge-1.xml` (`Loop own`, a picture header copied for every copy), section 1 `header1-merge-2.xml` (`MailMerge1 own`), section 2 `header1.xml` with `Loop other`, resolving to `one` |
| P14 picture v1 1, v1 3 | 1 item: `MailMerge1`, final `REF Loop` `KeepStored`. 3 items: `MailMerge1` to `MailMerge3` | 1 item: `Loop` in `header1-merge-1.xml`, final `REF Loop` `Resolved("one")`. 3 items: `Loop`, `MailMerge1`, `MailMerge2` in `-merge-1` to `-merge-3` |
| P14 picture loop-only | `header1-merge-1.xml` and `-2.xml` with `MailMerge1`, `MailMerge2` | The same parts with `Loop` and `MailMerge1` |
| P14 picture and text control and inner REF | Marks `MailMerge1`, `MailMerge2`, the header's `REF Loop` dangling | Marks `Loop`, `MailMerge1`, the header's `REF Loop` `own`, resolving to `one` |
| P14 text v1 2, legacy 2, v1 3 | n copies `header1-merge-1.xml` to `-n.xml`, final `REF Loop` dangling | Section 0 names `header1.xml` (`Loop own`), later sections `header1-merge-1.xml` onward (`MailMerge1`, `MailMerge2`), final `header1.xml` `Loop other` |
| P14 text v1 1 | `header1-merge-1.xml` with `MailMerge1`, final `REF Loop` `KeepStored` | No header copy. Both sections name `header1.xml`, `REF Loop` `Resolved("one")` |
| P14 text loop-only | Parts `header1-merge-1.xml`, `-2.xml` | Parts `header1.xml` (section 0, `Loop`) and `header1-merge-1.xml` (section 1, `MailMerge1`) |
| A1 logo-only header v1, loop-only | Marks `MailMerge1`, `MailMerge2` | Marks `Loop`, `MailMerge1`, the same parts |
| A4 nested ranges (text) | Count 7. Marks `MailMerge2`, `MailMerge3`, `MailMerge5`. Parts `header1-merge-1-merge-1.xml`, `header1-merge-1-merge-2.xml`, `header1-merge-2-merge-1.xml`, `header1.xml` | Count 6. Marks `Loop`, `MailMerge1`, `MailMerge3`. Sections name `header1.xml` (`Loop own`), `header1-merge-1.xml` (`MailMerge1 own`), `header1-merge-2-merge-1.xml` (`MailMerge3 own`), and `header1.xml` again (`Loop other`). Parts `header1-merge-1.xml`, `header1-merge-2-merge-1.xml`, `header1.xml`. The formatter calls `header1.xml title #3` once for its two sections |
| A4 nested ranges picture | Count 3, marks `MailMerge2`, `MailMerge3`, `MailMerge5` | Count 3, marks `Loop`, `MailMerge1`, `MailMerge3`, the same four parts |
| A4 superseded footer scalar loop-only | Parts `header1-merge-1.xml`, `-2.xml`, `footer1-merge-1.xml`, `-2.xml`, marks `Title`, `MailMerge1`, `MailMerge2` | Parts `header1.xml`, `header1-merge-1.xml`, `footer1.xml`, `footer1-merge-1.xml`, marks `Title`, `Loop`, `MailMerge1` |
| A4 superseded footer scalar nested | Six `-merge-N-merge-M` parts, marks `MailMerge2`, `MailMerge3`, `MailMerge5` | Parts `header1.xml`, `header1-merge-1.xml`, `header1-merge-2-merge-1.xml` and the matching footers, marks `Loop`, `MailMerge1`, `MailMerge3`. Count 6 on both |
| A6 plain header, A9 X2, A15 X9, A16 X10 | Marks `MailMerge1`, `MailMerge2` (X2 with `Title`), X10 `MailMerge1` to `MailMerge4` | `Loop`, `MailMerge1` (X2 with `Title`), X9 `Row`, `MailMerge1`, X10 `A`, `MailMerge1`, `B`, `MailMerge2` |
| A10 X8b v1, legacy, formatter, A21 G2 v1, formatter, A21 G6, A11 structural P14 header, A11 reference and if, A12 control table cell without a field v1, formatter, A12 scalar beside a text box field v1, formatter, A12 text box scalar beside a field v1, formatter | Count 5 where scalars count (2 where they do not). Copies `header1-merge-1.xml` and `-2.xml`, final `REF Loop` dangling. Formatter calls `item #0`, `#1`, then the two copies `#2`, `#3`, then `header1.xml #4` (`Header`, `TableCell` or `TextBox` location as the leg holds) | Count 4 (2). Section 0 and the final section name `header1.xml`, section 1 `header1-merge-1.xml`, `REF Loop` `own` then `other`. Formatter calls `item #0`, `#1`, `header1.xml #2`, `header1-merge-1.xml #3` |
| A13 X4 footer, X5 first and default, A14 X6, X7 | Copies of every referencing part per section, final references dangling | Section 0 names the template parts (`footer1.xml`, or `header1.xml` and `headerFirst1.xml`) with `Loop`, section 1 the `-merge-1` copies with `MailMerge1`, final references `other` |
| A19 S1 twin headers runs 0 to 3 | Package 3ec6f474 in every run | Package 31946ffe in every run, deterministic as before |

The other 26 legs are equal on both trees: P14 picture and text with 0 items and through mail merge sections, A2 footnote and comment bookmarks (a note or comment copied with the range renames its own bookmark in every copy, Approach 3), A9 Y1, Y2, Y6, Y3 and Z1, every A12 leg that still refuses until F-X333 (X8 on four routes, X8c, G4, G5, the header and footer table cells, the header block control, and the scalar beside a field inside a text box), and A20.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| The first copy keeps each name the template defines once, later copies are renamed | `Document::render_template` (`document.rs:52811`), `render_template_versioned`, `render_template_with_formatter`, Python `Document.render_template(data, grammar_version)` | `BodyIdentityState::for_template`, `keep_first_copy_names`, the `first_copy` argument, `remap_fragment_xml_identities` | Saved marks, references, `evaluate_fields` after reopen, header copies, count, formatter calls |
| Every reference kind of the inventory follows the rename | Same, and rich merge's companion remap | `reference_field_slot`, `reference_field_name`, `remap_reference_instruction` | E3, whole binaries |
| A kept name makes no header a copy | Same | F-X329's `renamed_names` | A13, the F-X329 rows |
| Renames outside template render | `mail_merge_sections_rich`, `mail_merge_rich`, region rows, `import_fragment`, building blocks, native `insert_document` | `from_documents`, `template_names` empty | O10, whole binaries |
| Excluded | WASM, CLI | No template surface | Inventory only |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `render_template_versioned(&mut self, data: &serde_json::Value, version: u32) -> Result<usize>`, range bookmark `Loop` | n items: `Loop` on item 1, `MailMerge1` to `MailMerge{n-1}` after it. 0 items: no `Loop` | Approach 1, 2 | A1 to A3 |
| References inside a later copy | Each kind of the inventory names that copy's fresh name | Approach 3 | A4, A12 |
| References outside the range | Resolve to item 1 | Decision | A1, A2, A7, A14, A15 |
| Relationship-free header named by the first copy | Shared with the template, no copy | Approach 4 | A13 |
| Name defined twice | Every copy renamed | `for_template` | A6 |
| Word copy within one document | The original keeps the bookmark | Microsoft Support | A11, pending |

## Dependency readiness

The backlog declares `**Depends on**: F-X329`. F-X329 is done (`docs/sprints/BACKLOG.md:911`), integrated at 615790ca and checkpointed at 9eeeec64, and this story's own row reads `pending`. Nothing else blocks implementation.

**Sequencing with F-X333.** F-X331 first, then F-X333, as the INT ruled (Q-F331-1). F-X333's acceptance table is written in this story's names. The composed tree applies `f331r3-apply.py` and `f331r4-apply.py`, then F-X333's revision 3 scripts with F-X329's variable named `first_story` and its revision 4 script (`DESIGN/r4/proto/comp/`). Whichever lands second reruns both stories' regressions on the integrated tree.

Re-pin at claim by content: `remap_fragment_xml_identities` allocates every name through `allocate_name`, `template_import_repeated_blocks` takes F-X329's state from `evaluation.identity_state`, the repeat arm skips empty copies before the import, `reference_field_name` still knows only `REF` and `PAGEREF`, and F-X329's `renamed_names` block reads as at `field.rs:6462-6478`.

## Acceptance criteria

Fixtures are built in code as the probe builds them. Each leg reduces to one string: marks in document order with their text, bookmark names in every other part, body references with `own` or `dangling`, each section's header and footer references, story text, REF, PAGEREF, NOTEREF, HYPERLINK and GOTOBUTTON evaluations after reopen, the count and the formatter calls. One `assert_eq!` compares the vector.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | O1, versioned, legacy and formatter, and `loop-only` | Marks `Loop=[one]`, `MailMerge1=[two]`. Section 0 names `header1.xml` with `ref Loop own`, section 1 `header1-merge-1.xml` with `ref MailMerge1 own`, the final section `header1.xml`. Evaluations `REF Loop \h => Resolved("one")`, `REF MailMerge1 \h => Resolved("two")`. Count 2 | Three routes | `template_range_first_copy_keeps_its_bookmark_names` in `crates/rdocx/tests/integration_test.rs`, after F-X329's test | none |
| A2 | O2, three routes, and 1 and 3 items | Every outside REF, PAGEREF and anchor `own`, REF `Resolved("one")`, PAGEREF `DeferredPagination` | Body references | Same | none |
| A3 | O2 with 0 items | As the predecessor: no marks, every reference dangles | Empty range | Same | none |
| A4 | O3 | Inside references follow their copies, outside ones resolve to `one` | Inside and outside | Same | none |
| A5 | O4 nested, groups `[["a1","a2"],["b1","b2"]]` and with the first group empty, E2 and E2b | Nested: `Outer=[group]`, `Inner=[a1]`, `REF Inner` gives `a1`. First group empty: `REF Outer` gives `group`, `REF Inner` dangles. E2, the whole range under `{% if item.show %}`, false for the first item: the first copy is empty and skipped, `Loop=[two]`, `REF Loop` gives `two`. E2b, with an unconditional paragraph before the condition: the first copy keeps and then drops `Loop`, `MailMerge1=[two]`, `REF Loop` dangles. Accepted outcomes (Q-F331-2) | Nested and conditional ranges | Same | none |
| A6 | O7 duplicate name, O8 taken generated name | O7 as the predecessor. O8 `MailMerge1=[taken]`, `Loop=[one]`, `MailMerge2=[two]` | Malformed input | Same | none |
| A7 | O5 row range, O6 two ranges, E7 TOC | `Row=[one]`, REF `one`. `A=[one]`, `MailMerge1=[two]`, `B=[one]`, `MailMerge2=[two]`. E7: `_Toc1=[one]`, the TOC anchor and its `PAGEREF _Toc1 \h` `own` | Row, sibling, TOC | Same | none |
| A8 | O9 scalar in its own copied header paragraph, versioned and formatter | Renders 4. Section 0 shares `header1.xml`. Calls `item #0`, `#1`, `header1.xml title #2`, `header1-merge-1.xml title #3` | F-X329 A10 with this rule | Same | none |
| A9 | O10 rich merge sections, and K2-rich-merge-noteref: a record body with `Loop` and `NOTEREF Loop \h`, a shared header with `NOTEREF Loop \h` and `HYPERLINK \l Loop`, two records | O10 unchanged. K2: marks `Loop=[body]`, `MailMerge1=[body]`. The second record's body `NOTEREF` names `MailMerge1`, where the predecessor wrote `Loop`. The shared header keeps `Loop` and resolves to the first record | Rich merge, intended change (pass 2 S3) | Same | none |
| A10 | Existing controls | Same outcomes. The F-X329 rows listed above are rewritten to their new values | Test plan | Final gate |
| A11 | Word 16.115, F-X322 item 9 (F-X329 A18 W2) | Record `body_bookmarks`, the header REF result and, with the amendment, the bookmark's paragraph | Word | none | Pending, non-gating |
| A12 | E3 and K1-switch-kinds, versioned and legacy | E3: copy 1's `NOTEREF`, both `HYPERLINK \l` forms, `GOTOBUTTON` and `REF` name `Loop`, copy 2's all name `MailMerge1`, and after the range all name `Loop`. K1: copy 1's `TOC \o "1-3" \b`, `INDEX \b`, `XE "entry" \r` and `XE "Loop" \r "Loop"` name `Loop`, copy 2's name `MailMerge1` in the slot, `XE`'s entry text `Loop` unchanged, and after the range all name `Loop`. No duplicate names | Every reference kind | Same | none |
| A13 | S2: a header with `REF Loop \h`, 1 and 3 items | 1 item: `Loop=[one]`, both sections name `header1.xml`, no `header1-merge-*.xml` part. 3 items: section 0 `header1.xml`, sections 1 and 2 `header1-merge-1.xml` and `-2.xml` | F-X329 predicate | Same | none |
| A14 | E6 header-owner range defining `HB` | `header1.xml` holds `HB` and `MailMerge1`, body `REF HB \h` gives `Resolved("one")` | Header owner | Same | none |
| A15 | E8 note-owner range defining `NB` | `footnotes.xml` holds `NB` and `MailMerge1`, body `REF NB \h` gives `Resolved("one")` | Note owner | Same | none |
| A17 | HX: `HYPERLINK "appendix.docx" \l "Loop"` inside the range and after it, versioned and legacy | Every copy and the outside link keep `\l "Loop"`, and the marks are `Loop=[one]`, `MailMerge1=[two]`. The predecessor also keeps `\l "Loop"`, with marks `MailMerge1`, `MailMerge2`. Revision 3 renamed the second copy's anchor to `MailMerge1` | A link into another document (pass 3 D1) | Same, and `reference_switches_are_whole_words_and_a_hyperlink_target_is_not_followed` in `field.rs` | none |
| A18 | HX2: `HYPERLINK "C:\library\Loop.docx" \l "Loop"`, and HX3: `HYPERLINK \o "C:\library\Loop" \l "Loop"`, each inside the range and after it, versioned and legacy | HX2 is unchanged in every copy, path and anchor: it has a target, so A17's rule applies. Revision 3 rewrote the path to `C:\library\MailMerge1.docx`. HX3 has no target: copy 1 and the outside link keep `\l "Loop"`, copy 2 names `\l "MailMerge1"`, and the tooltip `C:\library\Loop` is unchanged in every copy | Whole-word switches (pass 3 D1) | Same, and the unit test | none |
| A16 | E9 VML and E9b DrawingML text-box-owner ranges | Both refuse `invalid template: structural or unmatched delimiter in scalar text`, document unchanged, on both trees. F-X338 makes text-box ranges expand. The rule then applies there, since it shares the importer | Text-box owner, pinned until F-X338 | Same | none |

Predecessor RED, on F-X329's pass 3 worker tree: 39 of 98 legs differ (`DESIGN/r3/logs/impl-vs-i331.txt`), and the same 39 on revision 4's `base` and `i331`: A1, A2, A4, A5 (nested and E2), A6 O8, A7, A8, A9 K2, A12 (E3 and K1-switch-kinds), A13, A14 and A15. E2b differs only in its fresh name, dangling on both. A3, A6 O7, O10 and A16 are equal. Among F-X333's legs, G2, K1, the 40-item plain header, T5 and X8 with one item (no copy) differ in names or counts, and the others refuse on both. The 70 legs revision 2 also had give the same strings here as on r5 (`DESIGN/probes/legdiff.py` against `DESIGN/r2/logs/p331-probe-final.log`, only the 28 new legs differ). Of revision 4's new legs, HX, HX2 and HX3 differ from the predecessor in their marks, the predecessor renaming both copies' bookmarks, and HX3's second copy is the one whose anchor follows its copy. A17 and A18 are RED against revision 3's patcher, which renames HX's anchor and HX2's path (`DESIGN/F-X331-design-contract-pass-3.md`). FF refuses on both trees.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Outside references in body and headers, three routes | Resolve to the first copy | No rule, dangling |
| C2 | Two copies | Distinct names | M1, every copy keeps: duplicate names, every REF to `Loop` `KeepStored` |
| C3 | Name defined twice | Renamed as today | M2, no single-definition check: O7 publishes two `Loop` bookmarks |
| C4 | Main body names counted once | Kept | M3, the stored main part counted beside the model: nothing is kept |
| C5 | 0, 1, 3 items, nested, conditional | As A2, A3, A5 | A rule keyed on item index |
| C6 | Rich merge sections | Unchanged | A rule that also affects `from_documents` callers |
| C7 | NOTEREF, HYPERLINK, GOTOBUTTON in a later copy | Follow the copy | M4, the revision 1 kinds only: copy 2's `NOTEREF`, `HYPERLINK \l` and `GOTOBUTTON` name the first copy's `Loop` |
| C8 | One-item range with a referencing header | No header copy | M5, kept names still in the predicate: `header1-merge-1.xml` published for the first copy |
| C9 | TOC `\b`, INDEX `\b`, XE `\r` in a later copy | Follow the copy | M6, the three switch kinds dropped: copy 2's TOC, INDEX and XE name the first copy's `Loop` |
| C10 | A HYPERLINK with a target | Not followed | M7, the target rule removed: HX and HX2 rename the anchor in copy 2 |
| C11 | A backslash-l inside a quoted argument | Not the switch | M8, the switch found as a substring of any word: HX3's copy 2 keeps `Loop`, the slot read after the tooltip's `\l` |

## Rejected alternatives

As revision 1, plus:

- Narrow the inside-reference promise to REF, PAGEREF and anchors (pass 1 D1's second option). The INT ruled every reference kind follows its copy.
- Rename bare bookmark-name fields and `=` or `IF` operands. A name cannot be told from a function or literal without evaluating the field.
- Keep F-X329's predicate unchanged and justify the duplicate first-copy header (pass 1 S2's first option). The fix is one line and removes a duplicate part.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `template_range_first_copy_keeps_its_bookmark_names` in `crates/rdocx/tests/integration_test.rs` | A1 to A9, A12 to A16 |
| local scoped | regression | Predecessor: claim Base with only the new test, own target, `cargo test --locked --offline -p rdocx --test integration_test template_range_first_copy -- --nocapture` | RED as stated |
| local scoped | regression | Fixed source, same command | GREEN. Observed: `DESIGN/r4/logs/i331-probe.log`, and `i331-unit331.log` for the unit test |
| local scoped | regression | Mutants M1 to M8 from `DESIGN/r4/proto/mutants331/`, M1 to M6 ported by `patch` from revision 3's, M7 and M8 written by `DESIGN/r4/proto/r4-new-mutants.py`, sha256 in `DESIGN/r4/logs/r4-proto-and-mutant-shas.txt`, restore verified (`DESIGN/r4/logs/i331-chain.log`, "restored, 5 of 5") | Against `DESIGN/r4/logs/i331-probe.log`, 126 legs: M1 RED in 88, with duplicate names. M2 RED in 3, O7 publishing two `Loop` bookmarks and both O4 legs' fresh numbering. M3 RED in 43, every leg the rule changes. M4, the revision 1 kinds only, RED in 7: E3, K1-switch-kinds, HX3 and K2-rich-merge-noteref. M5 RED in 17, the one-item and first-copy header legs publishing `header1-merge-1.xml`. M6 RED in exactly the two K1-switch-kinds legs. M7 RED in the four HX and HX2 legs. M8 RED in the two HX3 legs. The unit test fails under M4, M6, M7 and M8 (`i331-mutant-*-unit.log`). Revision 3's 102 legs give revision 3's kill sets for M1 to M6 |
| local scoped | regression | Controls: lib filter `template mail_merge fragment rich_ reference_switches`, whole `integration_test` and `regression_test` on predecessor and fixed | Revision 4, in `DESIGN/r4/logs/`: the whole `integration_test` on `i331` gives 590 passed, 3 failed, 8 ignored, per test equal to revision 3's `i331` (`i331-integration-full.outcomes`). The one failure beyond the two environment tests is F-X329's own `template_range_copies_get_their_own_header_and_references`, whose output on `i331` and `comp` equals revision 3's, failing on the same 44 legs of "F-X329 rows this story changes" (`i331-fx329-worker.log`). The two shared failures need a git checkout and a built CLI binary the export lacks. Lib filter 94, the new unit test added. `regression_test` on `comp`: 2533 passed and 7 ignored, per test equal to revision 3's composed run (`comp-regression-full.outcomes`). Revision 3 observed `regression_test` 2533 passed and 7 ignored on `impl` and `i331` with equal per-test outcomes (`DESIGN/r3/logs/impl-regression-full.outcomes`, `i331-regression-full.outcomes`), and the composed tree holds this story's revision 4 reader, so the reader changes no regression outcome |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx --all-targets -- -D warnings`, prose check | On the composed tree `cargo fmt --all --check` and `cargo clippy --locked --offline -p rdocx-oxml -p rdocx --all-targets -- -D warnings` pass (`DESIGN/r4/logs/comp-fmt.log`, `comp-clippy.log`), and again on the final cut (`fin-fmt.log`, `fin-clippy.log`) |
| final sprint | oracle | F-X322 item 9 output | A11, informative |
| final sprint | risk rider | `/verify --full` with the hash harness and the Python suite | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the versioned template expansion paragraph, after F-X329's sentences: "The first copy of a range keeps each bookmark name that the template defines exactly once, so references from outside the range resolve to it, as Word keeps a copied bookmark with the original. Later copies receive fresh names, and every REF, PAGEREF, NOTEREF, GOTOBUTTON, TOC \b, INDEX \b and XE \r reference, every HYPERLINK \l without a target, and every hyperlink anchor inside a copy follows that copy. A switch is read as a whole word of the instruction, and a HYPERLINK with a target names a bookmark in that target, so it is left alone. A header or footer that only the first copy's kept names reference is not copied."
- `docs/hld/04-opc-and-packaging.md`, the rich mail merge section-mode sentence (lines 2201 to 2203): "Records after the first receive the fresh bookmark, control and drawing identities that flat section mode assigns, REF fields and anchors in the header and footer parts, notes and comments they imported follow those renamed bookmarks" becomes "Records after the first receive the fresh bookmark, control and drawing identities that flat section mode assigns, and the REF, PAGEREF, NOTEREF, GOTOBUTTON, HYPERLINK \l without a target, TOC \b, INDEX \b and XE \r fields and hyperlink anchors in their bodies and in the header and footer parts, notes and comments they imported follow those renamed bookmarks".
- `docs/hld/10-bindings-spec.md`, the template paragraph, after "Repeated list items retain one source numbering identity and level, so their sequence continues across iterations.": "A bookmark in a repeated range stays with the first iteration, so references from outside the range resolve to it, and later iterations receive fresh names."
- `docs/hld/14-development-backlog.md`: none.

## Risk routing

- **Shared semantic behavior with multiple consumers**: the allocator and the reference collector are shared with rich merge, `import_fragment` and building blocks. The keep rule is reachable only through `for_template` and `first_copy`. The new reference kinds also reach rich merge's companion remap, which the whole binaries compare (C6, C7).
- **Grammar, scope or empty collection**: 0 to 3 items, nested and conditional ranges, row, sibling, header, note and text-box owners, three routes.
- **Compatibility**: Microsoft's documented copy rule, and A11, pending.
- Not triggered: no parser or serializer, unit, layout rule, crate edge, public API, trait, generic, module, file or flag.

## Hash harness

Expected unchanged. Observed on the composed tree: `python3 scripts/hash_harness.py --check` reports "49 entries match" (`DESIGN/r4/logs/comp-hash-harness.log`, which starts with the source hashes, and `fin-hash-harness.log`).

## Implementation checklist

- [x] Re-pin by content at the claim Base, with F-X329 integrated
- [x] Predecessor RED with the new test only, own target
- [x] Product: Approach 1 to 4
- [x] GREEN, then M1 to M8 with sha256 and restore, and the `field.rs` unit test
- [x] Re-derive the changed F-X329 legs on the integrated F-X329 by running its test with this story, and rewrite only those
- [ ] Controls on predecessor and fixed, the whole `integration_test` and `regression_test` binaries
- [x] HLD 04 template and rich merge sentences, and the HLD 10 sentence
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X331, preserve first-copy bookmark references`, with `Tests,` and `Harness, deferred to final sprint gate, expected unchanged` trailer lines
- [ ] Record A11 when the F-X322 Word session returns, or carry it as pending

## Contract closure

The rule is stated once (Decision) with its primary source. Every reference kind is inventoried with its disposition, and each followed kind has an A-ID and a killing mutant: anchors, REF and PAGEREF (A1 to A4, M1, M3), NOTEREF, HYPERLINK \l and GOTOBUTTON (A12, M4), TOC \b, INDEX \b and XE \r (A12, M6), a HYPERLINK with a target left alone (A17, A18, M7), whole-word switches (A18, M8), TOC `\h` entries (A7), and the same kinds in rich merge (A9). The F-X329 legs this story changes are derived from F-X329's own test on its pass 3 worker diff. Every owner has one: body (A1 to A7), rows (A7), headers (A14), notes (A15), text boxes (A16, a pinned boundary). The edges are stated: empty range (A3), lost first copy (A5, accepted), malformed input (A6). Each mechanism has a mutant. The F-X329 rows this story rewrites are listed with old and new values. No public signature, cached projection, numeric rule, XML placement or performance budget is involved. The plan stays a draft until an independent contract pass finds it closed and the INT approves it.

## Findings outside scope

- FF: a legacy `FORMTEXT` field inside a body range, with `w:ffData/w:name` `Loop` and a bookmark `Loop`, refuses on the predecessor and with this story with `normalized result exceeds its preflight source work`, and with F-X333 with its named error, document unchanged. No header copy is involved. The INT registered it as a new story. The reference inventory records `w:ffData/w:name` as a definition, not followed.
- A `w:hyperlink` holding both `r:id` and `w:anchor` names a fragment in an external target, the element form of HX. The collector has renamed that anchor since before this story, for rich merge too. This story records it and changes nothing. F-X348 owns the repair (Q-F331-4).

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F331-1 | F-X331, F-X333, sequencing | Land F-X331 before F-X333 | Answered by the INT on 2026-11-14: F-X331 lands first |
| Q-F331-2 | F-X331 A5 | When the first imported copy drops the bookmark, through an empty nested range or a false condition (E2b), outside references dangle as on the predecessor. When the first copy is wholly empty it is skipped and the next copy keeps the name (E2) | Answered by the user on 2026-11-14: accepted for S96.1. The INT's ruling places E2 and E2b within that acceptance |
| Q-F331-3 | F-X331 A11 | The `extras.py` amendment of `DESIGN/word-fixtures/F-X331-word-step-draft.md` | Routed by the INT on 2026-11-14 to the F-X320 drafter, with the regex fix |
| Q-F331-4 | F-X331 inventory, rich merge | A `w:hyperlink` with an `r:id` and a `w:anchor` points into an external target, yet its anchor is renamed per copy and per record, as before this story. Recommended: register a small S96.1 story that leaves such an anchor alone in the collector and the patcher, with a leg for templates and rich merge, since the change reaches rich merge output older than this story and is not a template range rule | Answered by the INT: registered as F-X348 in S96.1 |
| Finding | F-X331 A16 | `{% for %}` ranges inside a VML or DrawingML text box refuse with `structural or unmatched delimiter in scalar text` | Answered: F-X338, "Expand template ranges owned by a text box" (`docs/hld/14-development-backlog.md:9630`) |

## Codex INT approval and evidence closure

Approved on 2026-11-14 after independent contract pass 5 reported zero defects, zero smells and the existing Q-F331-4 documentation nitpick. The three references above now explicitly route that finding to F-X348. The reviewed product contract is unchanged. The actual independent report is `.claude/reviews/F-X331-design-contract-pass-5.md`.

The pass 5 receipt under `/private/tmp/s961-f331-333-codex-c4/pass5/` closes the missing actual mutation and 49-entry hash observations. All 126 probe outputs and exact mutation kill sets match the retained custody expectations. The actual whole regression binary reports 2533 passed and 7 ignored. Bounded integration reports 586 passed, the one intentional F-X329 expectation failure, 8 ignored and 6 filtered. Implementation must rewrite exactly the 44 affected F-X329 rows. The four stalled external oracle cases and the two archive precondition limitations remain explicitly pending as described in passes 4 and 5. No whole integration success or native acceptance is claimed.

F-X353 now sits between F-X331 and F-X333. The rejected F-X333 revision 4 composition remains historical evidence only. Claim and implementation must re-pin to actual integrated providers and qualify all affected interactions.

Under the user's instruction to implement and integrate approved dependency providers, the INT approves a genuine LOCAL provider gate: the committed `template_range_first_copy_keeps_its_bookmark_names` asserting regression with actual claim-Base RED and fixed GREEN, the reference-switch unit controls, all eight required mutants, the exact 44-row F-X329 re-pin and its passing regression, applicable scoped fmt/clippy, and an independent zero-defect, zero-smell, zero-nitpick microscope. Its required dependency F-X329 is already done.

After that gate and integration, the integrated source must be an ancestor of each consumer Base. The provider-prefix checkpoint may set the existing run state completed and BACKLOG/CURRENT_SPRINT done with owner cleared. Keep this plan approved, all named final riders pending, and AS_BUILT and SPRINT_TRACKER untouched until actual final acceptance. Word A11, the four carried oracle cases, full integrated verification, Python/binding and risk-union gates remain due.

## First implementation evidence before code microscope pass 1

The Codex worker implements this approved contract in work/f-x331-codex from claimed Base aee9805920781706ad4b2cf860160edac21dfdab. The original approved contract identity was e705fdda197c345ad20526c55bd234e36d4bff50627a5348242f0bdc1d4ac4cd. Historical design pins and observations above remain attributed. At actual claim, field 1a57d36f and template 614b5f96 match the design Base, while Native document 070bdd12 and integration b8040f09 include F320. Only guarded reviewed source transformations were applied, preserving F320. Fixed product exactly matches independent pass 4/pass 5 field d661d72e, template f8c1710f and document 075a539d.

The new public regression is a genuine asserting function in the existing integration entrypoint, with function-local helpers and 126 exact reviewed observations. Actual claim-Base RED compiled and exited 101 on its expected-vector assertion, with all 126 observations equal to the reviewed Base and exactly 46 differences from fixed expectations. Actual fixed GREEN passed. The integrated F329 test then actually failed its old 70-row expectation vector, and exactly 44 changed rows were re-derived and updated, leaving the other 26 and every fixture unchanged. The final focused integration command passes both tests.

The actual bounded library filter passes 95 tests, including reference_switches_are_whole_words_and_a_hyperlink_target_is_not_followed. Formatting and strict rdocx all-targets/all-features clippy pass. The generated adapters report 26 in sync. Evidence and exact commands, logs, source guards and artifacts are under /private/tmp/s961-f331-implementation. The new integration artifact is 238c88893898ddb51a5ef93043bd8a607aea14a9860787f432eb330a8289ee7f, the bounded library artifact c34c44d9c783b9456a4062bb4ea965092fb51221536da788d3b63c9e8a5b0539. TEST/DEV opt-level 1 and stack 8388608 are semantic configurations, not timing or RSS qualification.

Initial controllers used the pinned Python 3.12 executable but omitted its bin directory from generic PATH. That actual environment remains recorded. The claim RED fixture and template/ref helpers invoke no Python child. After correcting generic PATH and verifying python3 reports 3.12.13, both final integration cases and all 95 library controls pass again on their identified unchanged artifacts without rebuilding. This is an explicit environment correction, not a retagged original result or a whole Python suite claim.

The eight required mutation observations are adopted with exact source/input applicability, not presented as new worker executions. Authenticated independent pass 5 sources match this product exactly, its retained M1/M2/M3/M5/M6 render logs reject 88/3/43/17/2 original cases, and its M4/M6/M7/M8 reader binaries actually fail their assertions. Earlier unchanged M4/M7/M8 render observations reject 7/4/2 cases as attributed in contract passes 4 and 5. The port changes reporter transport into the asserted vector, preserving fixture and observation semantics, and actual claim-Base/fixed results reproduce every original observation. PASS5-AUTHENTICATED.json and MUTATION-APPLICABILITY.json retain the hashes, distinct child/semantic outcomes and restore proof. No product or test criterion was weakened to reuse evidence.

E2/E2b and duplicate-name policy remain accepted. F338/F346/F348 residuals remain unchanged. F353 precedes F333 adoption. The approved HLD 04 and HLD 10 updates are implemented. No unapproved public API, file or module was added. No commit, integration, completion or microscope result is claimed. The plan stays approved, and the independent microscope and behavior commit checklist items remain unticked. The whole-binary checklist row stays unticked for final qualification, while applicable historical broad observations retain their exact source boundaries. Four stalled LibreOffice cases, historical archive precondition limitations, informative Word A11 and final integrated full/Python/binding/risk-union checks remain explicit acceptance debt. The hash baseline stays unchanged, with the final harness expected unchanged and deferred to the integrated gate.

## INT remediation disposition after code microscope pass1

Q-S961-INT-75 to Q-S961-INT-77 register3in-contract defects under existing A12/A17/A18, not new outside scope. The INT adopts the independent repair recommendations: align slot tokenization with admitted escaped quotes/backslashes and Unicode whitespace, recognize an external positional target after options, and select the actual first operand's byte range without matching inside a leading-spaced keyword. Preserve every non-target byte, accepted duplicate/first-empty limits and the non-template name-retention decision. The pre-existing REF span defect and newly reached NOTEREF consumer both require repair. Add exact assertion coverage for the28independent observations, including their4positive controls and all four routes. Add meaningful precise negative controls, refresh affected earlier mutation applicability, and repeat independent microscope until0defects0smells0nitpicks. Actual predecessor RED, fixed GREEN, source restoration, affected scoped checks and updated HLD intent remain required. This plan stays approved for bounded remediation of its existing slot-only contract, with no completed provider or final gate claim.

Worker acknowledgment: this disposition is reconciled with the retained claim implementation evidence. Previous local results remain historical for the bad frozen source. No clean microscope or preparation is claimed.

## Bounded remediation evidence before code microscope pass 2

The first code microscope is an actual 3 defects, 0 smells, 0 nitpicks result, retained unchanged. Its 28 public observations were ported to template_reference_slots_preserve_instruction_spelling in the existing integration entrypoint. Before modifying the bad source, the new assertion actually failed on 24 wrong cases and passed the 4 controls, child 101. BAD-SOURCE.json, its seven-file snapshot, 358-input manifest and original artifacts preserve that source independently of later links. The independent probe and witness identities remain unchanged.

Collector and remapper now share an internal decoded operand plus physical source span. Unicode separators, escaped quoted content, option values and positional operands are distinguished without rewriting unrelated bytes. External HYPERLINK addresses after options stay external. Leading whitespace and a keyword equal to the operand cannot select the keyword span. The additional 13-case reader assertion pins quoted escaped names, unrelated option collisions, a flag before an operand, and external ordering. HLD 04 and 10 state that intent. No new public API, module or dependency is introduced.

Current review candidate source identities are field b8a94c86418d8cd9957535fe696c512d5f8ad863bcd77fe8f15f6da9cba9319b and integration c1e2ce8a467d16983bd106681307c8dc6ce1f58af2bdeb60d940d89d9f502b03. Template f8c1710f and Native document 075a539d remain unchanged from the first implementation. FROZEN-PASS2.json and the 358-input manifest bind the complete candidate and its actual final producers. The earlier d661d72e and 185d74d4 pins remain historical bad-product and pre-API-replacement test identities, respectively.

Actual repaired public GREEN passes all three tests, covering the new 28 cases, original 126 observations and F329's 70 rows. The original 126 and F329 asserting functions are byte-identical to the first implementation, and all 126 printed repaired observations equal that prior GREEN. The 44 F329 repins and 26 unchanged rows remain exact. The bounded library filter actually passes 96 tests, including both reader assertions and all prior 95 controls.

The earlier blanket eight-mutant applicability statement is historical for the first frozen product. It is superseded for current evidence as follows. M1, M2, M3 and M5 retain their authenticated actual pass 5 observations: their mutation footprints and ten context lines remain exact and unique in current source, their allocator/header implementations are unchanged, and all current 126 downstream observations remain equal. No fresh execution of those four is claimed. M4, M6, M7 and M8 were freshly applied to the shipping source in this original worker and its original exclusive target. Each actually fails the 126-case public assertion and the original reader unit, child 101 without a compile error. Their actual changed original leg counts are 7, 2, 4 and 2. Each variant and binary is preserved, with exact fixed-source restoration after every variant and at completion. The new reader also runs in those actual lib binaries. MUTANTS-REFRESH.json, MUTANTS-RESTORE.json and UNAFFECTED-MUTANTS-APPLICABILITY.json retain the distinct fresh and historical evidence.

Before strict lint, the new public fixture helper's deprecated unescape_value call was replaced with normalized_value for XML 1.0. Pinned quick_xml 0.41.0 implements the old method by delegating to the same normalization and predefined nonrecursive entity resolver. TEST-HELPER-API-UPDATED.json preserves both test hashes and the dependency source hash. The bad-source RED and four fresh mutant receipts retain their actual earlier test-helper identity. Their fixtures, original126 function and F329 function are unchanged, with the final 28-case assertion independently rerun after this helper-only replacement. This is not a relabelled old-source execution.

After exact source restoration, a fresh Cargo command rebuilt the fixed producer and actually passed the three public tests and both reader units. Formatting and strict rdocx all-targets/all-features clippy pass for that restored source. All commands use Rust 1.97.1, pinned oracle and Python 3.12 bins, locked/offline/jobs 2, stack 8388608 and consistent TEST/DEV opt-level 1. These are semantic observations without a timing, RSS or native final qualification claim. Logs, per-child results, source guards and artifacts are retained under /private/tmp/s961-f331-implementation and /private/tmp/s961-f331-remediation1.

The approved contract and all final riders remain in force. Independent code microscope pass 2 reports 0 defects, 0 smells and 0 nitpicks on this exact source, closing pass 1 D1/D2/D3 for local implementation. The microscope checklist item is now ticked. Final integration/provider checkpoint, user Word session and integrated broad/Python/oracle acceptance remain pending. The hash baseline remains unchanged. E2/E2b, duplicate-name policy and F338/F346/F348 residuals remain as accepted.

## Final acceptance preparation

The INT authorized /complete-feature F-X331 --prepare after fully reading independent code microscope pass 2, SHA256 e20025dc1f04b5adf86670f2ed324a567656ba5d7463707bdfecde65cfd90005. Its actual verdict is 0 defects, 0 smells and 0 nitpicks. It independently replays all 28 repaired public observations and adds 32 successful public challenges. Q75/Q76/Q77 are closed for design and local implementation on the frozen source. Formal provider completion still requires actual integration and the named LOCAL checkpoint.

The genuine LOCAL F-X331 first-copy reference gate is satisfied by the actual claim-Base 126-case RED, repaired 126-case GREEN, 28-slot RED/GREEN, both reference-switch readers, all eight required mutation observations with their distinct fresh and reused provenance, exact 44 of 70 F329 repins and passing assertion, 96 scoped library controls, fmt, strict clippy and the clean independent microscope. Preparation consumes these valid observations without broad reruns. Product, integration and HLD bytes remain exactly those authenticated by FROZEN-PASS2.json and the review.

The structured handoff uses sprint-final-acceptance. The plan stays approved. Whole integrated integration_test/regression_test, four carried LibreOffice controls, /verify --full with the hash harness, Python/binding and risk-union checks, F-X286 NativeAll/PythonAll and RSS/timing, hosted CI and the three-host SemVer union remain due at final acceptance. Word A11 remains informative and pending. No whole-native, Python, full harness, user session or final qualification was run for preparation. Historical design runs reporting 49 entries match retain their exact earlier composed-source identities and logs. They are not executions on the present feature source. The baseline remains byte-identical to claim HEAD at a15fbb00dd2dc2f2b1574cc208a6b2709a349cd1a31c3985221f816cb2ce47eb. The final hash result is deferred, expected unchanged.

The worker does not update sprint totals, statuses, AS_BUILT or SPRINT_TRACKER. Integration and the explicitly authorized LOCAL provider-prefix checkpoint remain with the INT, including proving the integrated source is an ancestor of each consumer Base. Final checklist items remain unticked. Both authentic code microscope reports are included unchanged with the labelled behavior commit. The following structured-handoff commit records that behavior commit as its Head ancestor. No push is authorized.
