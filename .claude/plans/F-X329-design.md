# F-X329, Give template range copies their own header pictures and references

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: none
**Test gate**: regression

Draft revision 4 of 2026-11-13. It answers design contract pass 3 (`DESIGN/F-X329-design-contract-pass-3.md`, sha256 d3b0f457, closed, 0 defects, 0 smells, 4 nitpicks) and the INT's routing of that pass. Revision 3 is kept as `DESIGN/F-X329-design.rev3.md` (sha256 926959d8) with its pass 2 finding table, revision 2 as `F-X329-design.rev2.md` (b57b6485) and revision 1 as `F-X329-design.rev1.md` (237c7a6a). Pass 3 closed every pass 2 finding.

| Finding | Where answered | How |
|---|---|---|
| N1 | Residual refusal, A12, HLD impact, Q-F329-3 | The follow-up is F-X333, "Credit template range header copies in the scoped Field work ledger" (`docs/hld/14-development-backlog.md:9580`), widened under Q-S961-INT-45 to any field beside a scalar in a copied header or footer paragraph, X8c included. F-X333 removes the A12 refusal and the HLD 10 sentence. Q-F329-3 is answered |
| N2 | Approach | The revision 4 prototype diff is `DESIGN/proto/f329r5-proto.diff` (2c4996f6), the three files against their f0ada780 bases |
| N3 | Residual refusal, A12, C13, M12 | The check finds a `fldSimple` or `instrText` element by its local name and the Word namespace, read with a `quick_xml` reader, not by raw bytes. New leg G2, literal text `instrText fldSimple` beside `{{ title }}` in a copied header paragraph, renders on revision 4 and refuses under mutant M12, which restores the byte match. New leg G4, a scalar beside a `PAGE` simple field in a copied footer paragraph, refuses |
| N4 | HLD impact | "a scalar tag and a field instruction or simple field" |

Pins: canonical `sprint/s96.1` at b4cfc02f. Since f0ada780 it changed no crate source and added F-X333, F-X334 and F-X335 to `docs/hld/14-development-backlog.md` after line 9580, so every citation of revision 3 holds, including backlog lines 9540 to 9548. `field.rs` 85c4d0b7, `template.rs` c0aacb25, `document.rs` 1cea5d93 and `integration_test.rs` a244bdbd (`DESIGN/logs/r4-base-file-shas.txt`). Every `field.rs` citation in this plan is given at f0ada780, equal to b4cfc02f: `import_document_fragment_content` `:5584-5611`, the importer loop `:6450-6531`, the copy record `:6522-6526`, `equivalent_fragment_leaf_part` `:7001-7031` and its call `:6454`. Design evidence lives in `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1` (`DESIGN`). Revision 4 of this plan ran in a `git archive b4cfc02f` export at `/private/tmp/s961-f320-329-r4-f329-export` with its own target, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, the pinned oracle bin first on `PATH`, removed with `rm -r` after the runs (`DESIGN/logs/cleanup.txt`). The probe is `DESIGN/probes/fx329_probe_r5.rs`, the earlier legs plus `fx329_probe_r5` (G2 and G4). Logs: predecessor `DESIGN/logs/r5-fx329-base-run1.log`, prototype `r5-fx329-proto-run1.log`, mutants `r5-fx329-mutant-*.log` with `r5-fx329-mutant-shas.txt`, controls `r5-f329-proto-controls-lib.log`, whole binaries `r5-f329-proto-integration-full.log` and `r5-f329-proto-regression-full.log`, harness `r5-f329-proto-hash-harness.log`, the run summary `r5-f329-chain.log`. The prototype is revision 5 of the design prototype: `DESIGN/proto/field.f329r4.rs` (d5a63ef3), `template.f329r5.rs` (0d921c70) and `document.f329r2.rs` (b2c30bfb), hashes in `r5-fx329-proto-shas.txt`. Revision 3 evidence (`r4-*` logs) holds for every leg revision 4 does not change. The prototype is evidence only and is not a product change.

## Problem

As revision 1, with the observations re-run at e3ffa6c9. A versioned or legacy `{% for %}` range is expanded by importing one copy of the range per item through `Document::template_import_repeated_blocks` (`crates/rdocx/src/document.rs:53200-53340`) and `import_document_fragment_content` (`field.rs:5584-5611`), and published by `render_grammar` (`template.rs:2544-2915`). Four causes:

1. **No provenance for a copied header.** A header with a relationship is copied by the importer (F-X318 Rule 1 gives it fresh identities), and the copy becomes a template owner that `render_grammar` cannot bind (`template.rs:2862-2865`): `invalid template: expanded owner has no prepared source provenance`.
2. **A leaf header is reused.** `equivalent_fragment_leaf_part` (`field.rs:7001-7031`) maps a relationship-free header onto the destination's equal part, so its REF keeps a name no copy holds.
3. **Each copy draws from a fresh identity state.** `import_document_fragment_content` builds `BodyIdentityState::from_documents` per call (`field.rs:5597`). Earlier copies are unpublished, so every copy gets `MailMerge1` and content control id 1, in body ranges, row ranges and sibling ranges alike.
4. **A copied header's drawing ids are not reserved** until the copy is published.

Observed on the predecessor (`r3-fx329-base-run2.log`), `items` = `["one", "two"]`, `title` = `TITLE`:

| Leg | Header content | Predecessor |
|---|---|---|
| P14 picture | range bookmark `Loop`, header picture with REF and anchor to `Loop` | refuses, no provenance, for 1, 2 and 3 items |
| P14 text, X4 footer, X5 first and default, X7 even with the setting on | the same REF without a picture | renders, one shared part, every REF dangles, marks `MailMerge1` repeated |
| X6 even with the setting off | as X7 | renders, `evaluate_fields` refuses on `headerFirst1.xml` (the F-X327 defect) |
| X8, X8b | `{{ title }}` in the same paragraph as the REF, and in its own paragraph | renders 3, shared header, REF dangles |
| A9 | REF plus a `{% if items %}` block | renders 2, shared, REF dangles |
| X2 | range bookmark, header control plus `{% if %}` | renders 2, shared header correct, body marks `MailMerge1` twice |
| Y1, Y2, Y6, Y3, Z1 | no range bookmark. Control plus `{% if %}`, control plus scalar, header bookmark plus scalar, REF to a body bookmark before the range, header bookmark that the range body references | render correctly with one shared header |
| T5 control and inner REF | REF to `Loop` and a block control inside the range | `MailMerge1` twice, REFs not found, control ids `1`, `1` |
| X9, X10 | row range with bookmark `Row` and control `w:id="7"`, two sibling ranges with bookmarks `A` and `B` | `MailMerge1` twice and control ids `1`, `1`, and `MailMerge1` four times |

## What Word does, and the decision

As revision 1. HLD 04 already promises each copy fresh bookmark, control, drawing, note, comment and relationship identities (`docs/hld/04-opc-and-packaging.md:2210-2215`), Word models a header per section, and a shared header cannot resolve for any copy because every copy's bookmark is renamed. Decision: **a range copy gets its own header and footer parts, with fresh identities, exactly when the part references a bookmark the copies rename, and those references follow the copy.** Every other header or footer stays shared, as today, which is correct because it is the same for every copy.

### Native Word check, informative

W2 and W1 as revision 1, inputs in `DESIGN/word-fixtures/` with `SHA256SUMS`, for the user's Word 16.115 session planned for F-X322. Under the reviewer's Nitpick 3 they are informative: the decision follows from the HLD 04 contract and cannot be reversed by W2. A11 records them without gating approval.

## Spec reference

- `docs/hld/04-opc-and-packaging.md`, lines 2210 to 2215, the versioned template expansion paragraph.
- `docs/hld/04-opc-and-packaging.md`, lines 2174 to 2198, F-X318's header and footer copy rule.
- `docs/hld/04-opc-and-packaging.md`, lines 2230 to 2232, "Equivalent reuse is limited to ... relationship-free leaf payloads."
- `docs/hld/10-bindings-spec.md`, lines 2908 to 2936, template grammar and owners.
- `docs/hld/14-development-backlog.md`, F-X329, lines 9540 to 9548.

## Approach

Three files change: `crates/rdocx/src/field.rs`, `template.rs` and `document.rs`. The prototype diff is `DESIGN/proto/f329r5-proto.diff` (2c4996f6, `field.f329r4.rs`, `template.f329r5.rs` and `document.f329r2.rs` against `field.r3base.rs`, `template.base.rs` and `document.base.rs`, the f0ada780 files, equal at b4cfc02f).

### 1. One identity state per render

As revision 1. `BodyIdentityState` and `from_documents` become `pub(crate)`. `import_document_fragment_content` gains `identity_state: Option<&mut BodyIdentityState>` before `template`, building a fresh state on `None`. `import_content_staged` passes `None`. `TemplateEvaluation` gains `pub(crate) identity_state: Option<crate::field::BodyIdentityState>`, `None` in both constructors, and `template_import_repeated_blocks` takes it out before each import, builds it from the candidate on first use, passes it on both selection arms (the `Bytes` arm calls `import_document_fragment_content` directly and then `package_authoritative_body_fragment`), and puts it back.

### 2. Under template repeat, a header or footer is copied only when it references a renamed bookmark

`FragmentConflictPolicy` gains the private field `fresh_identity_stories: bool`, `false` in `reuse_equivalent` and `rename_all`, set only by `pub(crate) const fn for_template_repeat() -> Self`, read by `pub(crate) const fn fresh_identity_stories(self) -> bool`, beside the existing `for_native_insert_document` precedent. Both selection arms of `template_import_repeated_blocks` pass `for_template_repeat()`.

In `import_fragment_content_with_state`, before the closure loop, when the bit is set:

```rust
// Under template repeat, every bookmark name the selected content and the
// notes and comments the import copies define is renamed in each copy. A
// header or footer that references one of them cannot be shared.
let renamed_names = if policy.fresh_identity_stories() {
    // body_identity_values(..).bookmark_names over `fragment_xml` (the
    // selected content), each entry of `note_copies`, and the comment
    // dependency XML `Document::fragment_comment_dependency_xml` selects,
    // each wrapped by `wrap_fragment_companion`
    Some(names)
} else {
    None
};
```

Those are exactly the sources of the importer's own identity map (`field.rs:6693-6720`), so a name is in the set only if the copies rename it. A header that references a bookmark in a footnote outside the range stays shared (A20).

`equivalent_fragment_leaf_part` takes `renamed_names: Option<&HashSet<String>>` (its one call, `field.rs:6454`) and, for a header or footer content type, returns `None` when `body_identity_values(&wrap_fragment_companion(source_bytes))?.reference_names` meets the renamed set. A header or footer with a relationship is copied as before, by `equivalent_fragment_leaf_part`'s existing leaf rule.

**Deterministic reuse.** `equivalent_fragment_leaf_part` returned the first byte-equal destination part found by iterating `OpcPackage::parts`, a `HashMap` (`oxml-opc/src/package.rs:253`), so with two byte-equal candidates the reused part followed per-process hash order. It now collects every equal candidate, returns the source's own part name if it is among them, and otherwise the lowest part name:

```rust
// `parts` is a hash map. Choose among equal parts deterministically: the
// part with the source's own name, otherwise the lowest part name.
let mut equal = /* every part equal in bytes, relationship-free, same content type */;
if equal.iter().any(|part_name| part_name == source_part) {
    return Some(source_part.to_owned());
}
equal.sort();
equal.into_iter().next()
```

This change is in the shared importer, so `import_fragment` and building blocks under a reuse policy become deterministic too. Their output changes only where two or more destination parts are byte-equal to the source part, and then from a hash-order choice to a fixed one.

Why references only. A header holding a control, a bookmark, a drawing or a reference to a name outside the range is the same for every copy, so sharing it is correct and its saved bytes do not change (A9). Reduced to "any reference" (M7) the rule copies a header whose REF names a bookmark before the range (Y3), which then gets two needless copies.

### 3. A copied header or footer runs its own program

The importer records each fresh header or footer copy in the existing `note_copy_sources` list as `(StoryKind::Header or Footer, source part, 0, destination part, 0)` (`field.rs:6522-6526`). Non-template callers pass a list they discard. In `render_grammar`:

- `story_origins: HashMap<(StoryKind, String), usize>` starts with every header and footer program by part. The allocation loop maps each copied part to its source's origin, records the source in `copied_stories`, and skips the entry in the note replay. A copied note keeps its existing path.
- In the structural publication loop, a structural edit for a header or footer in `copied_stories` that no current program owns any longer is dropped with its binding, and `changed` is set. That is a header that only the range's section break referenced, replaced by its copies (`loop-only`).
- **After that loop, each copy runs its own program.** The current programs whose `(kind, part)` is a copy are parsed with `parse_program`, using the copy's related scoped source when one exists, validated with `validate_program_numbering`, evaluated with `evaluate_program_blocks(program, &program.blocks, &mut Vec::new(), &mut evaluation, true)` in the root scope, as every template header is, structurally replayed with `replay_program(.., Some(&mut allocations), .., true, ..)`, published through `canonical_root_base` and `template_publish_program_source` or `template_publish_program`, and bound in `copy_bindings` by key with a `checked_clone` of its execution.
- The expanded loop binds an owner from `bindings` as before, or from `copy_bindings` with the copy's own `ParsedProgram`. Any other unbound owner keeps the existing refusal, and a leftover entry in either map is "prepared template owner disappeared".

Return count and formatter. The returned count is the number of scalar occurrences in every rendered owner, as the predecessor counts copied notes (probe `N1-note-scalar-same-paragraph`, 5 on both trees). A copied header's scalars count once per copy: X8b returns 5 (two items, two copies, the template header that the final section still names), where the predecessor's shared header returned 3. `render_template_with_formatter` calls the callback once per scalar occurrence in expanded-owner order, each copy's call at the copy's own location: X8b calls `Body:/word/document.xml item #0`, `#1`, then `Header:/word/header1-merge-1.xml title #2`, `Header:/word/header1-merge-2.xml title #3`, `Header:/word/header1.xml title #4`.

### 4. A copied header's drawing ids stay reserved

As revision 1. `template_import_repeated_blocks` claims the drawing ids of each header or footer part the import appended into the pending set.

### Residual refusal

A copied header or footer paragraph that holds a scalar beside a field cannot render yet. The pass 2 trace locates the cause: `WordOperationWork::reserve_source_publication_copy` (`rdocx-oxml/src/text.rs:4153-4189`), reached from `ScopedWordOperation::repeat_source` (`rdocx-oxml/src/document.rs:8408-8455`), holds Field allowance only for Field intervals frozen at ingress. A copied header's Field bytes trace to no admitted piece, so re-serializing the copy's paragraph around a scalar finds no credit and sets the sticky refusal. Copied notes pass because notes are frozen at ingress as model paragraphs. The field need not be renamed: X8c, a `{{ title }}` beside an unrenamed `PAGE` field in a copied header, refuses the same way on the revision 3 prototype (`r4-fx329-r3oncomposed-run1.log`). Two attempts to carry a scoped source onto the copy (`field.f329r3b.rs`, `field.f329r3c.rs`) did not change it.

Until F-X333 lands, the copy pass refuses before any publication. Directly after `parse_program` of each copy, every item whose `program.scalars[index]` is not empty and whose raw bytes hold a field element returns `template_error("a copied header or footer paragraph holds a scalar beside a field")`, which displays as `invalid template: a copied header or footer paragraph holds a scalar beside a field`. A field element is a start or empty tag whose local name is `fldSimple` or `instrText` and whose namespace, from its own declaration or the item's scope, is the Word namespace (or is unbound), read with a `quick_xml` reader:

```rust
/// Whether `raw` holds a `w:fldSimple` or `w:instrText` element, by local
/// name and namespace, so literal text that spells either name does not count.
fn holds_field_element(raw: &[u8], scope: &BTreeMap<String, String>) -> bool
```

The document is unchanged, as for every template refusal. On the predecessor both templates render with one shared header whose REF to `Loop` dangles and a repeated `MailMerge1` (X8, and X8c, whose separate REF paragraph is what forces the copy), so both move from a wrong render to an atomic refusal. F-X333 (`docs/hld/14-development-backlog.md:9580`, Q-S961-INT-45) credits the copied Field intervals, turns them into correct renders on every route, and removes this refusal.

### What does not change

- Rich mail merge and region rows (`rename_all`), `import_fragment` and building blocks (`reuse_equivalent`, the bit unset). F-X318 A7 reuse holds (controls).
- References from outside a range to a bookmark inside it dangle on both trees (P14 final section, T4). F-X331 owns them (Q-F329-5).
- A template header whose only section was inside the range stays in the package, unreferenced, after its copies replace it (A4).

### Semver

`rdocx` (published 0.17.0) gains no public item and changes no public signature. Output changes only where the predecessor refused or saved repeated identities or dangling references: picture headers referencing a range bookmark render (A1, A2), text, footer, first and even parts referencing one are copied and resolve (A3, A13, A14), repeated bookmark names and control ids across copies become distinct (A5, A15, A16), and the return count grows by one per copied scalar (A10). Headers whose sharing is correct keep their bytes (A9, A20). Reuse among byte-equal parts becomes deterministic in every importer consumer (A19). Inputs such as X8, X8c and G4 move from a wrong render to an atomic refusal until F-X333 (Residual refusal). Patch level.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Each copy of a range gets distinct names, control ids and non-visual drawing ids | `render_template`, `render_template_versioned`, `render_template_with_formatter`, Python `render_template(data, grammar_version)` | One `BodyIdentityState` per render | Saved marks and ids, REF evaluation |
| A header or footer referencing a renamed bookmark is copied, renders through its own program, and its references follow the copy | Same | `for_template_repeat`, `renamed_names`, `story_origins`, `copied_stories`, `copy_bindings` | Section to part mapping, per-section references, REF evaluation, scalars, count, formatter calls, reopen |
| Other headers and footers stay shared | Same | `equivalent_fragment_leaf_part` | Saved bytes equal to the predecessor |
| Copied drawing ids unique | Same | Pending drawing set | `wp:docPr` per part |
| Unchanged | `mail_merge_rich`, `mail_merge_sections_rich`, region rows, `import_fragment`, building blocks, Native `insert_document`, WASM, CLI | Policy bit unset, or no import | Controls, F-X318 tests |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| `render_template_versioned(&mut self, data: &serde_json::Value, version: u32) -> Result<usize>`, picture or text header referencing the range bookmark, n of 1, 2, 3 | n copies `header1-merge-1.xml` to `-n.xml`, section k names copy k, references `MailMerge{k}`, `Resolved(item k)`. Copy `wp:docPr` ids 2 to n+1. Returns n plus one per copied scalar | `template.rs:2544-2915`, `field.rs:6450-6531`, `:7001-7031` | A1 to A3 |
| `render_template(&mut self, data)` | As versioned | `document.rs:52795` | A1, A10 legacy legs |
| `render_template_with_formatter(&mut self, data, formatter) -> Result<usize>` | One callback per scalar occurrence, copies at their own locations, in expanded-owner order | `document.rs:52899-52908` | A10 |
| Header whose sharing is correct | Shared, saved bytes equal to the predecessor | Approach 2 | A9 |
| Scalar beside a field instruction or simple field in a copied header or footer paragraph | Atomic refusal, document unchanged, until F-X333. Literal text naming those elements renders | Residual refusal | A12, A21 |

## Dependency readiness

The backlog declares `**Depends on**: none` (`docs/hld/14-development-backlog.md:9544`). `docs/sprints/BACKLOG.md:911` reads `pending`. F-X318 and F-X319 are `done` and integrated. F-X327 is `done` and integrated at 40103978 (`docs/sprints/BACKLOG.md:909`). Its plan names F-X329 (`.claude/plans/F-X327-design.md:143`): a copied default or first reference is laid out and keeps its physical owner, and a copied even reference while the setting is off is unplaced and evaluated without one. On the composed tree (f0ada780 with this prototype) X6 resolves exactly as X7: each even copy's `REF MailMerge1 \h` and `REF MailMerge2 \h` resolve to `one` and `two`, and the template header's `REF Loop` keeps its stored display (`r4-fx329-proto-run1.log`), which is F-X327's ownerless evaluation. F-X329 integrates after F-X327, so it reruns F-X327's regressions on its integrated tree. F-X331 depends on F-X329. F-X320 edits disjoint functions of `document.rs` and the same rerun rule applies. Re-pin by content at claim.

## Acceptance criteria

Fixtures: the probe's `seed` (P14) and `authored` builders. `authored` writes header, footer and first-header paragraphs directly, and puts a `Title` bookmark paragraph before the range. Data `{"items": ["one", "two"], "title": "TITLE"}` unless named. Each leg reduces to one string, the section to part mapping with `own`, `other` or `dangling` per reference, the marks, the control and drawing ids, each header and footer part's text, every REF evaluation (an `evaluate_fields` error recorded as text), the count and the formatter calls, and one `assert_eq!` compares the vector. Every refusal leg asserts the document's saved bytes are unchanged.

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|---|
| A1 | P14 picture, 2 items, versioned and legacy | Renders 2. Sections 0 and 1 name `header1-merge-1.xml` and `-2.xml`, `MailMerge1 own` and `MailMerge2 own`, `Resolved("one")` and `Resolved("two")`. Final section `header1.xml`, REF `Loop` `KeepStored` | Both routes | `template_range_copies_get_their_own_header_and_references` in `crates/rdocx/tests/integration_test.rs` after `rich_merge_header_and_footer_copies_follow_renamed_bookmarks` (`:33420`) | none |
| A2 | P14 picture, 1 and 3 items | As A1 per copy, `wp:docPr` 2, 3, 4 in the copies and 1 in the template header | Same | Same test | none |
| A3 | P14 text, 1, 2 and 3 items | As A1 and A2 without pictures | Same | Same test | none |
| A4 | `loop-only`, picture and text | Only the copies are named by sections, both `own`. `header1.xml` stays in the package with its relationship and no section names it | Same | Same test | none |
| A5 | Range with a body REF to `Loop` and a block control `w:id="7"` | Marks `MailMerge1`, `MailMerge2`, control ids `1`, `2`, REFs `one` and `two` | Same | Same test | none |
| A6 | Plain header, no reference | One shared `header1.xml`, marks `MailMerge1`, `MailMerge2` | Same | Same test | none |
| A7 | Picture and text, 0 items | Unchanged from the predecessor | Same | Same test | none |
| A8 | `mail_merge_sections_rich` on the same body, 2 records | Unchanged from the predecessor | Rich merge | Same test | none |
| A9 | Y1 control plus `{% if %}`, Y2 control plus `{{ title }}`, Y6 header bookmark plus `{{ title }}`, Y3 REF to `Title` before the range, Z1 header bookmark `HdrMark` referenced from the range body, no range bookmark | One shared header, every saved package part byte-equal to the predecessor's (`DESIGN/logs/r3-fx329-a9-bytes.txt`, which also shows X2 differing only in `word/document.xml`, its now distinct body marks), counts 2, 3, 3, 2, 2 | Correct sharing kept | Same test | none |
| A10 | X8b, `{{ title }}` in its own header paragraph beside the REF paragraph, versioned, legacy and formatter | Renders 5 on each. Each copy shows `TITLE` and resolves its REF. Formatter calls `item #0`, `#1`, `header1-merge-1.xml title #2`, `header1-merge-2.xml title #3`, `header1.xml title #4` | Scalars, count, locations | Same test | none |
| A11 | A9 of revision 1: REF plus `{% if items %}` in the header | Renders 2. Each copy shows `gated` and resolves its REF | Structural blocks in copies | Same test | none |
| A12 | X8, `{{ title }}` in the same paragraph as the REF, versioned, legacy, formatter and `loop-only`, X8c, `{{ title }}` beside a `PAGE` field with the REF in its own paragraph, and G4, `{{ title }}` beside a `PAGE` simple field in a copied footer paragraph, formatter | Each refuses `Other("invalid template: a copied header or footer paragraph holds a scalar beside a field")`, document unchanged, and the formatter route makes no callback at all, because the copy pass refuses before formatting. The predecessor renders G4 with one shared footer whose REF dangles | Residual refusal | Same test | F-X333 turns this row into renders and removes the refusal |
| A21 | G2: `{{ title }}` beside the literal text `instrText fldSimple` in a copied header paragraph, the copy forced by a REF paragraph, versioned and formatter | Renders 5 on both routes. Each copy shows `TITLE`, the literal text and its own resolved REF (`MailMerge1` to `one`, `MailMerge2` to `two`) | The refusal check reads elements, not bytes | Same test | none |
| A13 | X4 footer with the REF, X5 first and default headers with the REF and `w:titlePg` | Two footer copies, and copies of both headers per section, every in-range REF `own` and resolved | Footers, first pages | Same test | none |
| A14 | X7 even with `set_even_and_odd_headers(true)`, X6 even with the setting off | Both: copies made, each even copy's `REF MailMerge1 \h` and `REF MailMerge2 \h` resolve to `one` and `two`, the template header's `REF Loop` keeps its stored display | Even headers, F-X327 | Same test | none |
| A15 | X9 row range with bookmark `Row` and a cell control `w:id="7"` | Marks `MailMerge1`, `MailMerge2`, control ids `1`, `2` | Row ranges | Same test | none |
| A16 | X10 two sibling ranges with bookmarks `A` and `B` | Marks `MailMerge1` to `MailMerge4` | Several ranges | Same test | none |
| A19 | S1: default and first headers both plain `Company`, byte-equal, named by the range section and the final section, rendered four times in one process | Every run names `header1.xml` for each default reference and `headerFirst1.xml` for each first reference, package 3ec6f474 in every run. The predecessor gives one fixed answer per process but not the same across processes: both range references name `header1.xml` in `r4-fx329-base-run1.log` and `run2.log`, and `headerFirst1.xml` in `r4-fx329-r3oncomposed-run1.log` and in the pass 2 reviewer's run | Deterministic reuse, every importer consumer | Same test | none |
| A20 | S2: a footnote outside the range defines `NoteMark`, the header references it, the range holds no bookmark | One shared `header1.xml`, as on the predecessor. Revision 3 copied it | Narrowed predicate | Same test | none |
| A17 | Existing controls | Same outcomes | Template, merge and fragment tests | Test plan | Final gate |
| A18 | W2 and W1 in Word 16.115 | Recorded | Informative | none | F-X322 Word session |

Semantic predecessor RED: A1 and A2 (refusal), A3, A4, A13, A14 X7 (shared, dangling, repeated marks), A5, A6, A15, A16 (repeated marks or ids), A10 (count 3, shared header with dangling REF), A11 (shared, dangling). A7, A8 and A9 are equal on both trees. A12 renders wrongly on the predecessor and refuses here. The test uses only public API present at e3ffa6c9, so it compiles on the predecessor.

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| C1 | Picture and text P14, versioned and legacy, 1 to 3 items | Own copies, resolved | No copy programs (M1, refusal or unrendered copies in every copied leg) |
| C2 | Text header referencing the range bookmark | Copied | Leaf reuse kept (M2, shared `header1.xml` with `Loop` dangling) |
| C3 | Body REF and control, row range, two ranges | Distinct names and ids | A state per copy (M3, RED in A5, A6, A15, A16, X2 and A19) |
| C4 | Picture, 2 and 3 items | Distinct `wp:docPr` | No drawing claim (M4, `2` and `2`) |
| C5 | Header referenced only in the range | Renders | No superseded skip (M5, RED in both `loop-only` legs and X8 `loop-only`) |
| C6 | Template header also named outside the range (P14, X8b) | The template header is still published and formatted | A skip without the owner check (M6, RED in every leg whose template header a section outside the range still names, the template header keeping `{{ title }}` or losing its binding) |
| C7 | REF to a bookmark outside the range | Shared | A rule copying any referencing header (M7, RED in A9 Y3 and A20) |
| C8 | Structural block in a copied header | Rendered in each copy | No structural replay of copies (M8, RED in A11 and the revision 1 structural leg) |
| C9 | Correctly shared headers | Bytes equal to the predecessor | Any rule that copies them |
| C10 | Byte-equal candidate parts | The source's own part, else the lowest name | Lowest name only (M9, RED in A19: the first references name `header1.xml`) |
| C11 | Header referencing a name outside the range in a note | Shared | Names from every note and comment part (M10, RED in A20) |
| C12 | Scalar beside a field in a copied paragraph | The named template refusal | No check (M11, RED in A12: the internal `Oxml` message returns) |
| C13 | Literal text spelling a field element name beside a scalar in a copied paragraph | Renders | A raw byte match (M12, RED in A21 only: G2 refuses on both routes) |

Omitted axes. Notes keep the existing copy path. Python reaches the Native routes only.

## Rejected alternatives

- Share the header and rewrite its references to the first copy. Later sections would show the first item, and a template-held part would change.
- Let the first copy keep the template's names. That is a contract change, and it is F-X331's to decide.
- Copy every header or footer holding any identity (revision 2). It changed correct renders and refused one (pass 1 D2).
- Format a copy with its origin's execution (revision 2). It fails as soon as the copy's bytes differ from the origin's around a scalar (pass 1 D1).
- Carry a scoped source onto the copy. Tried twice in revision 3, it does not clear the residual refusal.

## Test plan

| Timing | Category | Test | Asserts |
|---|---|---|---|
| local scoped | regression | New `template_range_copies_get_their_own_header_and_references` in `crates/rdocx/tests/integration_test.rs` after `rich_merge_header_and_footer_copies_follow_renamed_bookmarks` | A1 to A16, A19 to A21 |
| local scoped | regression | Predecessor: claim Base with only the new test, own `CARGO_TARGET_DIR`, `cargo test --locked --offline -p rdocx --test integration_test template_range_copies -- --nocapture` | RED as stated under Acceptance criteria |
| local scoped | regression | Fixed source, same command | GREEN |
| local scoped | regression | Mutants M1 to M12 as `DESIGN/proto/mutants329r5/` applies them, each with sha256 (`r5-fx329-mutant-shas.txt`) and a verified restore (`r5-f329-chain.log`, "restored") | Each RED on the legs C1 to C13 name, observed on the revision 4 prototype (`r5-fx329-mutant-*.log` against `r5-fx329-proto-run1.log`, compared with `legdiff.py`): M1 every copied-header leg, M2 every text, footer, first, even and structural copied leg, M3 A5, A6, A15, A16, X2 and A19, M4 the picture P14 and `loop-only` legs, M5 the three `loop-only` legs, M6 every leg whose template header a section outside the range still names, M7 Y3 and A20, M8 the two structural-header legs, M9 A19 only, M10 A20 only, M11 the A12 legs only (G4 included), M12 the two A21 legs only. Each kill set equals revision 3's (`r4-fx329-mutant-*.log`) apart from the new legs: M1 and M2 also kill G2 and G4, and M6 kills G2, because they stop or break copies |
| local scoped | regression | Controls on predecessor and fixed: `cargo test -p rdocx --lib -- template mail_merge fragment rich_`, and the whole `integration_test` and `regression_test` binaries | Same per-test outcomes. Observed on revision 4 (prototype r5): the lib filter passes 93, the predecessor's count (`r5-f329-proto-controls-lib.log`). The whole `integration_test` binary has per-test outcomes equal to the predecessor's, 590 passed, 8 ignored and the same two failures, which come from the export having no git checkout and a missing local file (`r5-f329-proto-integration-full.outcomes` against `r4-f329-base-integration-full.outcomes`). The whole `regression_test` binary passes, 2532 passed and 7 ignored, and its per-test outcomes equal the predecessor's (`r5-f329-proto-regression-full.outcomes` against `r4-f329-base-regression-full.outcomes`). The first regression run was stopped by a machine restart and rerun in full by `DESIGN/probes/r5_f329_resume.sh` |
| local scoped | risk rider | `cargo fmt --all --check`, `cargo clippy -p rdocx --all-targets -- -D warnings`, `python3 scripts/prose_check.py` | Pass |
| final sprint | oracle | W2 and W1 in Word 16.115 | A18, informative |
| final sprint | risk rider | `/verify --full` with the hash harness and the Python suite | Pass, harness unchanged |

Test gate: regression.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the versioned template expansion paragraph (lines 2210 to 2215): after "before publication." add "In template range expansion, copies draw from one identity allocator for the whole expansion. A header or footer that a copied section names and that references a bookmark the copies rename is copied with the range and runs its own template program, so its references and scalars follow that copy. Any other header or footer stays shared."
- No change to the reuse sentence at line 2231, which keeps governing `import_fragment`, building blocks and rich merge.
- `docs/hld/10-bindings-spec.md`, the template paragraph (lines 2908 to 2936): after "crossed container boundaries fail without mutation." add "A header or footer copied with a repeated range fails without mutation when one of its paragraphs holds both a scalar tag and a field instruction or simple field." F-X333 removes that sentence.
- `docs/hld/14-development-backlog.md`: none.

## Risk routing

- **Shared semantic behavior with multiple consumers**: the reuse rule and the identity state are template-only through the policy bit and the evaluation, and rich merge, `import_fragment` and building blocks are compared unchanged (A8, controls, F-X318 A7).
- **Grammar, scope or empty collection**: 0 to 3 items, versioned, legacy and formatter, picture, text, footer, first, even, plain and structural headers, row and sibling ranges (C1 to C9).
- **Native oracle**: A18, informative.
- Not triggered: no unit, layout rule, crate edge, trait, generic, module, file, flag or public signature.

## Hash harness

Expected unchanged. `scripts/hash_harness.py` runs only `crates/rdocx/examples/generate_all_samples.rs`, which calls no template, merge, fragment import or building block method. Observed: `python3 scripts/hash_harness.py --check` on this revision's prototype reports "49 entries match" (`DESIGN/logs/r5-f329-proto-hash-harness.log`, which starts with the three source hashes, d5a63ef3, 0d921c70 and b2c30bfb). Any delta at implementation blocks.

## Implementation checklist

- [x] Re-pin by content at the claim Base, F-X327 and F-X320 composition
- [x] Predecessor RED with the new test only, own target
- [x] Product: Approach 1 to 4, the deterministic reuse, the narrowed predicate and the copy field check
- [x] GREEN, then M1 to M12 with sha256 and restore
- [x] Controls on predecessor and fixed, the whole `integration_test` and `regression_test` binaries
- [x] HLD 04 and HLD 10 sentences
- [x] Independent `/microscope` review
- [x] Labelled behaviour commit `F-X329, give template range copies their own header pictures and references`, with `Tests,` and `Harness, unchanged` trailer lines

## Contract closure

Every promised operation has an entry point and an A-ID: refusal removed (A1, A2, A4), own parts and resolved references (A1 to A4, A13, A14), scalars, count and formatter locations in copies (A10), structural blocks in copies (A11), distinct identities (A2, A5, A6, A15, A16), unchanged correct sharing (A9, A20), deterministic reuse (A19), unchanged boundaries (A7, A8), the residual refusal until F-X333 (A12), and literal text beside a scalar (A21). Each mechanism has a mutant with its killing legs. The predicate was searched against every identity category the reviewer named. No cached projection, numeric rule or performance budget is involved. The plan stays a draft until an independent contract pass finds it closed and the INT approves it.

## Findings outside scope

- References from outside a range to a bookmark inside it dangle after expansion on both trees. F-X331, "Keep references from outside a template range resolving to its repeated bookmarks", owns it under Q-S961-INT-41 (`docs/hld/14-development-backlog.md:9560`) and depends on F-X329. It is expected to change A1's final-section expectation and possibly the copy predicate, so its plan rebases on this one.

## Open questions

| ID | Affected F-IDs and A-IDs | Decision and recommendation | Status and answer/source |
|---|---|---|---|
| Q-F329-1 | F-X329 Approach 2, F-X318 A7 | Confine the no-reuse rule to template repeat | Answered B by the pass 1 ruling, adopted |
| Q-F329-2 | F-X329 decision, A18 | Approve on the section model with W2 and W1 informative | Answered A by the pass 1 ruling, adopted |
| Q-F329-3 | F-X329 A12, HLD 10 | The residual refusal: a scalar beside a field in a copied header or footer paragraph | Answered by the user under Q-S961-INT-43 and Q-S961-INT-45: F-X333 (`docs/hld/14-development-backlog.md:9580`), after F-X329, credits the copied Field intervals, covers any field beside a scalar including X8c, and removes this plan's A12 refusal and HLD 10 sentence. Until it lands A12 refuses with the named template error |
| Q-F329-4 | F-X329 A4 | Leave the superseded template header in the package | Answered A by the pass 1 ruling, pinned in A4 |
| Q-F329-5 | Findings outside scope | References from outside a range to a bookmark inside it | Answered: F-X331 under Q-S961-INT-41, after F-X329 |

## INT approval, 2026-11-14

The claude INT approves revision 4 (sha256 624bcdd0) after 4 independent design contract passes, the last with 0 defects, 0 smells and 1 nitpick (`.claude/reviews/F-X329-design-contract-pass-4.md`). The evidence paths `proto/`, `logs/`, `probes/` and `word-fixtures/` in this plan are relative to `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1/`, where revisions 1 to 3 are also kept. The pass 4 nitpick is taken at implementation: `holds_field_element` resolves a prefix through every in-scope ancestor declaration, not only the field element and the item scope, with a leg for a rebinding on an intervening `w:r`. F-X333 removes the A12 refusal later, and F-X331 changes which copy keeps a range's bookmark names, so the implementation keeps their rows and seams as this plan states. The Word 16.115 items W1 and W2 stay informative and do not gate this story.

## INT clarification, microscope pass 1 scope, 2026-11-14

Recorded by the claude INT from microscope pass 1 (`~/rdocx-temp-custody-20261112/s961-f329-impl-1/reviews/F-X329-microscope-pass-1.md`, 1 defect, 3 smells and 3 nitpicks). Every finding is fixed inside this story.

- D1. The residual refusal covers every paragraph of a copied header or footer, at any depth. The copy check walks the child programs of tables, cells and block controls as well as the top-level items, so a scalar beside a field in a header table cell, a footer table cell or a header block control gets the named A12 refusal, never the internal preflight error. The formatter route makes no callback before that refusal. The Residual refusal text in this plan reads "every paragraph, at any depth," in place of "every item". A12 gains the table-cell, footer table-cell and block-control legs, each on the direct and the formatter route, and a control leg keeps a table cell with a scalar and no field rendering. F-X333 later replaces the refusal with rendering and consumes these legs.
- S1. A header or footer with its own relationships is copied per range copy even when it holds no reference, which fixes Problem cause 1 for logo-only headers. The HLD 04 sentence is reworded to state the rule the code applies, a header or footer stays shared only when it has no relationship of its own and no reference into the range. A1 gains a logo-only header leg on the predecessor and the fix, with the saved docPr ids, and the Semver line records the refusal removed for it.
- S2. A copy that no section names after expansion is removed from the package with its relationship, so nested ranges leave no intermediate `header1-merge-N.xml` holding raw tags. A4 gains a nested-range leg that pins the saved part list and the `document.xml` relationships, and a mutant that keeps the orphans must fail it.
- S3. A2 gains a footnote leg, a footnote inside the range defining a bookmark that the header references, and a comment leg built the same way. Each copy's REF resolves to its own note or comment copy. The reviewer's mutant N1, which drops the copied note names, and a matching comment mutant join the mutant set and must each fail.
- N1. The predecessor and fixed whole-binary controls are rerun in matching environments, so the `git ls-files` difference no longer appears, or the writer records the one environmental test by name with both outcomes.
- N2. Each new error, "copied story has no original prepared provenance" and "copied story part ... is missing", is reached by a leg if a public route reaches it. Otherwise it is an internal invariant, and the writer records why no public route reaches it.
- N3. Gaps in the `MailMerge` bookmark numbers when a copied header holds its own loop are accepted. Names are unique, not sequential, and keeping the shared identity state keeps the saved bytes stable. The plan records this as accepted behaviour.

## INT clarification, microscope pass 2 scope, 2026-11-14

Recorded by the claude INT from microscope pass 2 (`~/rdocx-temp-custody-20261112/s961-f329-impl-1/reviews/F-X329-microscope-pass-2.md`, 1 defect, 1 smell and 2 nitpicks). Every finding is fixed inside this story, and the pass 1 clarification stands.

- D1. The copy check blames a field only on the paragraph whose own scalars sit beside it. `holds_field_element` skips Word `w:txbxContent` subtrees, because the recursion already checks text box content as child programs. A scalar in a copied header paragraph whose text box holds a field renders, and so does the mirror case. A12 gains both text box legs on the direct and the formatter route, and a mutant that restores the whole-paragraph scan must fail.
- S1. A superseded template header or footer that no section names after expansion is removed from the package with its relationship, by the same helper that removes unnamed copies, so no saved part keeps raw template tags. This replaces the answer to Q-F329-4 and the A4 text that kept the superseded part. A4 pins the saved part list and relationships on the `loop-only` and nested legs with a footer scalar and a REF, HLD 04 says that every header or footer no section names is removed, and a mutant that keeps the superseded part must fail. Any saved-byte change on an existing leg is recorded, and the hash harness must still match.
- N1. The A2 note and comment legs pin which copy owns which bookmark by the footnote and comment ids.
- N2. Gaps in drawing ids after unnamed copies are removed are accepted, as for the bookmark names in the pass 1 N3.

The reviewer also found that `{{ item }}` inside a footnote within a range refuses with `missing template path` on the Base and on this story, because note programs run once in the root scope. That is older than this story and is registered separately as F-X339 under Q-S961-INT-50.

## INT clarification, microscope pass 3 scope, 2026-11-14

Recorded by the claude INT from microscope pass 3 (`~/rdocx-temp-custody-20261112/s961-f329-impl-1/reviews/F-X329-microscope-pass-3.md`, 0 defects, 1 smell and 1 nitpick). Removal covers the template parts the range copies replaced and the copies themselves, once no section names them, which narrows the pass 2 S1 wording. The HLD 04 sentence states that scope and no more, so its closing clause promises only that neither a replaced part nor a copy keeps raw template tags in the saved package, and it names the removal of any image that no remaining relationship reaches. The reviewer's outside findings, a zero-item range or a false condition that drops the only section naming a header, and a related header that no section names keeping raw tags, behave the same on the Base and are registered as F-X341 under Q-S961-INT-52.

Checklist note, 2026-11-14, claude INT at integration: the items are implemented and evidenced in `~/rdocx-temp-custody-20261112/s961-f329-impl-1`, and the worker ticked them in its behaviour commit `ac00e1db`. Microscope passes 1 to 3 widened the story by INT ruling at `a2b3c903`, `16a61e2b` and `e1dac60d`. The copy check now covers paragraphs at any depth and skips text box content, a header or footer with its own relationships is copied per range copy, unnamed copies and the template parts they replaced are removed with their relationships and unreached images, and the note and comment legs pin ownership by id. The predecessor fails 60 of the 70 legs, every mutant M1 to M19 fails the new test, the lib filter, `integration_test` and `regression_test` outcomes match the predecessor in matching exports apart from the new test, the hash harness reports 49 entries matching, and independent microscope passes 1 to 4 ended at 0 defects, 0 smells and 0 nitpicks. The `loop-only` picture, text and logo legs no longer save the superseded `header1.xml`. The informative Word 16.115 W1 and W2 exports (A18), `/verify --full` and the F-X327 and F-X320 reruns on the integrated tree stay pending at the final gate. Its outside findings are registered as F-X339 and F-X341.

## Local provider checkpoint, 2026-11-14

The claude INT records the scoped local gate as passed at integration. F-X329 owns per-copy header and footer parts for template range copies, which F-X331, F-X333, F-X336, F-X339 and F-X341 build on. It actually passed the predecessor RED on 60 of 70 legs on a Base export, the new test GREEN twice with M1 to M19 each RED and every restore hash-checked, the lib filter, `integration_test` and `regression_test` outcomes equal to the predecessor in matching exports apart from the new test, strict clippy, format, the hash harness at 49 entries and prose, and independent microscope passes 1 to 4 ending at 0 defects, 0 smells and 0 nitpicks. The source is integrated at `615790ca`, the squash of the reviewed worker head `049434cb`. The worker's gitignored progress file went with its worktree, and its content is carried by the consumed handoff in custody. The informative Word 16.115 W1 and W2 exports, `/verify --full`, the F-X327 and F-X320 reruns on the integrated tree and every final sprint obligation stay pending. No AS_BUILT or SPRINT_TRACKER entry is written here.


## Q3176, F329 A2 retained-comment expectation reconciliation

This bounded amendment reconciles the original A2 comment-bookmark row with the subsequently adopted F407 final ownership law. It changes no product code, comment topology, fixture, other expected row, digest or baseline. The historical original70 success vector and actual current failed observation remain retained evidence. Root adoption and independent assessment apply to this exact appendix and its one-row source candidate, not to an inferred whole-sprint pass.

The original A2 fixture retains its original comment root0 definition while its loop removes that root's physical anchors. Copied definitions and copied anchors do not supply an original root's missing anchor. F407 expressly refuses that final candidate before publication rather than deleting retained definitions, changing parentage or borrowing copied anchors. The current implemented check is crates/rdocx/src/comments.rs:5738. The governing selected contract is .claude/plans/F-X407-design.md:77 and79, with the original loop0/1/2 refusal criterion at176. Independent actual-row/source classification590c69d0 records this precise conflict in .claude/reviews/S96.1-F329-current70-delta-classification-codex-pass1-20261205.md, D1.

For this existing A2 input, the adopted law supersedes its earlier destructive successful-publication expectation. The exact new expected outcome is the existing native Other template orphan-root0 refusal, unchanged receiver true and empty calls. The existing format!("{outcome} {comments}") contributes one terminal space because no saved comment output exists on refusal. That space remains exact expected data. concat! framing of two raw segments avoids source trailing whitespace without trimming or normalizing the assertion. The other69 expected row strings, order, all input construction and every test statement remain exact. The full original whole70 assertion remains deciding.

This reconciliation supplies no new comment-copy success capability and does not qualify any carried provider. It does not invent a healthy repeated-copy fixture to rescue the old expectation. Genuine retained-reference success is already distinguished by document::tests::f407_conditional_retained_reference_is_a_genuine_affected_success at crates/rdocx/src/document.rs:65182. Its existing legacy/grammar1/formatter controls with enabled false/true retain the actual original external reference, assert result1 and original graph/held-state preservation. Existing no-change controls in f407_template_comment_scope_and_work at65598..65614 assert result0 and exact receiver/held-state preservation. The existing work control at65656..65663 also verifies a no-change call enters no new ownership proof. These existing positive/no-change bodies remain unchanged and are reused by actual source/configuration applicability, not relabeled as new execution. They reject blanket comment refusal without claiming unsupported repeated-copy success.

HLD04:3752..3762 already requires physical per-owner marker counts, retained root anchors and atomic refusal with earlier error priority. HLD10:5631..5641 already states the same Native/Python publication rule, genuine conditional retained-reference success and unchanged no-change behavior. No HLD change is needed for this one-row reconciliation. No public API, new module, feature, quota, Source permission or provider completion is added.

The original failed53376/d04b02 whole70 record remains failed. Correcting this one adopted-behavior conflict does not explain or repin any of the nine remaining digest mismatches, including Q865. Current Capture2 source stays unchanged until its actual terminal/fullpost. After independent assessment and Root application, actual full70 feedback plus applicable existing F407 healthy/no-change controls remain required. No test is hidden, skipped or weakened, and all49 deterministic baseline entries remain unchanged.

## INT adopted F395 output reconciliation for five F329 controls

INT adopts independent recommendation `.claude/reviews/S96.1-Q865-F395-five-output-contract-reconciliation-codex-pass1-20261205.md` under the standing user ruling to resolve findings without another question. This is an explicit prospective contract refinement for Q3172 and Q3177 through Q3180 before any digest edit. The complete-frame writer introduced at a1a82273347afba17c8ac2b6496ffaa79ef24572 and the approved F-X395 writer contract require publication of the retained paragraph namespace frame. This selected lexical behavior composes with these five exact controls.

The original A9 complete predecessor part-byte equality remains authoritative for all other bytes and cases. For Y1, Y2, Y6, Y3 and Z1 only, accept the independently authenticated additions in Q865-CURRENT-ARCHIVE-COMPARISON1: four paragraph-start namespace chunks311/302/311/302, totaling1226 main-part bytes, and one240-byte header paragraph-start chunk in Y2 and Y6. Every other XML byte, package member and order, expanded element/attribute/text/order tree, reference, owner, Field, callback, content and input remains protected. This permits neither namespace stripping nor a generic namespace-addition tolerance.

| Exact case | Genuine historical expected prefix | Qualified current complete archive SHA-256 |
|---|---|---|
| A9 Y1 control and if | 0b7de88b | 3746861f79ccb66eac83123a7618d4a4716d8afd5886241ac1380391cd0e4330 |
| A9 Y2 control and scalar | 05371fcd | b3097029fc3114bc126f5c6ae63075592315e7799c9528cc7cd5491596e2126b |
| A9 Y6 bookmark and scalar | e52df617 | 035cf92a7bc7c7d48506bdde3e92a283d89cef63ddca6bbc18fdf3291ec51103 |
| A9 Y3 reference before the range | ade0cebd | 759e4534d0a8e3f6824241d2c4b445e5896ce0a035b2d5b19fe015a40dec69ed |
| A9 Z1 header bookmark referenced from the range | 13b1e535 | ca9f09873cb4913bbb307622ad2d9c7e331ae9ae60f025c5346c1202367c73f8 |

Historical13b1e535 and its complete archive remain immutable predecessor evidence. Historical9e78bd05 and the failed observations at53376/d04b02 and59186/8dd442 remain failed at their actual source epochs. Current Z1ca9f0987 contains none of the old two hyperlink-local Word declarations. Its entire difference from13b is the exact F-X395 paragraph-frame output listed above. For this current epoch, the requirement to reproduce the historical13b ZIP is expressly superseded by these exact qualified additions, not silently waived. The active current oracle may be updated through a separately reviewed candidate and must then pass its actual whole70 body. No expected-value change or current whole pass is claimed by this contract amendment itself.

A19 is excluded until its genuine F-X331 historical reference supplies the missing31946ffe package evidence. The49 deterministic hash baselines remain unchanged. F-X355's broader producer/copy/final-owner mechanism, B1/B2, public recipes and carried provider work remain due in S96.2. Existing final native/schema, installed, resource, compatibility, harness and sprint gates remain mandatory.

## INT adopted A19 extension of the qualified F395 output class

INT adopts independent review `.claude/reviews/S96.1-Q865-A19-historical-F395-extension-codex-pass1-20261205.md`. This expressly supersedes the preceding temporary A19 exclusion. The genuine F-X331 reference at71b2cb7d1fabdcfe2d8b9e12fd4dda013d8277c8 was actually built and its unchanged whole70 body passed at Root48809, personally waited7f77a0. All five previously retained historical complete archives were reproduced, and the missing A19 archive was recovered without changing any historical expected value. This is reference evidence only, not a current-source gate.

For the four exact A19 S1 twin-header repetition rows, historical complete SHA-25631946ffeb0f9db8f333186b42adbabb824b1015d812e31ba835bbf7b492efa58 and current complete SHA-256f76037071d49b10aa0cf4aea2343edb8497677a725a639f9dd059480c1107420 have the same12 member names and order. Eleven entire payloads are identical. The sole main-part difference is the same four paragraph-start namespace insertion chunks311/302/311/302, totaling1226 bytes. Exact insertion reversal reconstructs the complete old XML and expanded element/attribute/text/order trees agree. No opaque child, reference, identity, header, part or other byte change is accepted.

The prospectively permitted current A19 prefix isf7603707 for these four rows only. Together with the preceding five A9 cases this qualifies nine exact current package expectations across six input families under F-X395's declared frame-publication policy. A separately reviewed candidate and actual current whole70 run remain required. Preserve all historical complete archives, all old failed assertions, original13b predecessor evidence and all49 deterministic harness baselines. This grants no namespace-removal algorithm, broad F-X355 implementation, completed provider, new capability or final sprint pass.
