# F-X329 design contract review, pass 2

Independent review of `F-X329-design.md` draft revision 2, sha256 b57b6485, against `.claude/commands/design.md` "Design validation before approval" and "Contract closure pass", `.claude/commands/microscope.md` step 4, `CLAUDE.md` and `.claude/WORKFLOW.md`, and against pass 1 (`F-X329-design-contract-pass-1.md`, sha256 2d3febaa). The reviewer is not the author. Every `plan:N` below is a revision 2 line. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f320-f329-design-1`. Other paths are relative to the canonical root.

## Verdict

Not yet approvable, on two Smells and one open user decision. No Defect. Every pass 1 finding is closed: copies run their own programs, sharing that was correct is byte-equal to the predecessor, the HLD 04 sentence is confined, and the whole `regression_test` binary passes on revision 3. The two Smells are a pre-existing nondeterminism in the reuse function this plan edits, which I observed between two predecessor runs, and a renamed-name set wider than what the copy renames. Q-F329-3 (A12) is a user decision, and my ruling below agrees with the drafter that it needs an `rdocx-oxml` admission change, with a scoped story description. Two Smells, four Nitpicks.

## Pin and source verification

- The draft is pinned at e3ffa6c9. `git diff e3ffa6c9 7b318d85` changes no file under `crates/rdocx` or `crates/rdocx-oxml`, so at 7b318d85 every cited source line holds: `field.rs` 8b1027df, `template.rs` c0aacb25, `document.rs` 1cea5d93, `integration_test.rs` a244bdbd, `rdocx-oxml/src/document.rs` 27d5427f.
- Canonical has since moved. The local `sprint/s96.1` HEAD is dcb5a909, which integrates F-X327 at 40103978 (`docs/sprints/BACKLOG.md:909` now reads `done`). That changes `crates/rdocx/src/field.rs` to 85c4d0b7: eleven lines inserted at `:3260`, the F-X327 ownerless branch. Every `field.rs` citation in this plan is below that point and shifts by 11: `import_document_fragment_content` `:5573-5600` to `:5584-5611`, the importer loop `:6439-6520` to `:6450-6531`, the copy record `:6511-6515` to `:6522-6526`, `equivalent_fragment_leaf_part` `:6990-7020` to `:7001-7031`, its call `:6443` to `:6454`. `template.rs` and `document.rs` are unchanged at dcb5a909. The F-X327 hunk applies cleanly to `DESIGN/proto/field.f329r3.rs` (the composed file is 738a40f3, and the same hunk on `field.base.rs` reproduces dcb5a909's 85c4d0b7 exactly).
- The prototype hashes match plan:22: `field.f329r3.rs` 22846caf, `template.f329r3.rs` d7f0d0f1, `document.f329r2.rs` b2c30bfb, `f329r3-proto.diff` fd65fe4a, `field.f329r3b.rs` d8c3d05d, `field.f329r3c.rs` 760c5609.
- `docs/hld/14-development-backlog.md` now registers F-X331 at `:9560`, "Keep references from outside a template range resolving to its repeated bookmarks", depending on F-X329, under Q-S961-INT-41 (`docs/sprints/CURRENT_SPRINT.md:353-355`). That answers Q-F329-5, which plan:258 still shows as with the user.

## Runs made for this pass

One `git archive 7b318d85` export at `/private/tmp/s961-f320-329-cp2-export` with its own target `/private/tmp/s961-f320-329-cp2-target`, toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`. Both paths were removed with `rm -r` at 2026-11-13T18:10:54Z. `DESIGN/probes/fx329_probe_r3.rs` ran as an extra integration binary.

| Run | Result |
|---|---|
| Probe on the predecessor and on revision 3 | 42 leg lines each. Revision 3 equals `r3-fx329-proto-run3.log` on every leg (`legdiff.py`). The predecessor equals `r3-fx329-base-run3.log` except X6 and X7, see S1 |
| Predecessor against revision 3 | Y1, Y2, Y6, Y3 and Z1 are absent from the difference list, as A9 says. Every other leg differs as the A-table says |
| Recorded mutants M1 to M8 against `r3-fx329-proto-run3.log` | Each changes the legs C1 to C8 name. M6 also changes A9, X4, X5, X6 and X7, a wider kill than C6 states |
| Whole `regression_test` binary on revision 3 (`field.f329r3.rs`, `template.f329r3.rs`, `document.f329r2.rs`) | 2,538 tests: 2,531 passed, 7 ignored, 0 failed, in 1,311 s. The plan's filtered controls are now backed by the whole binary |
| X8 traced on revision 3, with a temporary `eprintln!` at each refusal site of `rdocx-oxml/src/text.rs` and `document.rs` | See the A12 ruling |
| Revision 3 with F-X327's `field.rs` hunk composed in (738a40f3) | Equal to revision 3 on every leg except X6, where `evaluate_fields` no longer refuses: each even copy's `REF MailMerge1 \h` and `REF MailMerge2 \h` resolve to `one` and `two` and the template header's `REF Loop` keeps its stored display, exactly X7's outcome |

## Pass 1 findings

| Finding | Status | Evidence |
|---|---|---|
| D1 | Closed. A copied header runs its own program, parsed from its own source, evaluated in the root scope, structurally replayed and published, then formatted with its own items. X8b renders 5 on all three routes, and the formatter calls name each copy's own part. The one residue is A12, ruled below | plan:94-103, `template.f329r3.rs:2899-2967`, my X8b rerun |
| D2 | Closed. Copying is limited to a header or footer whose references meet the names the copies rename. Y1, Y2, Y6, Y3 and Z1 equal the predecessor (`DESIGN/logs/r3-fx329-a9-bytes.txt`, every package part), and the control-plus-`{% if %}` refusal is gone. M7 now has a killing leg (Y3). S2 below is a residue of the predicate | plan:71-92, :161 |
| D3 | Closed. The HLD 04 sentence is confined to template range expansion and the reuse sentence at `:2231` is left alone | plan:215-216 |
| S1 | Closed. Footer, first, even-on and even-off legs, the F-X327 composition and the rerun obligation | plan:145, :165-166 |
| S2 | Closed. Row-range and two-range legs, M6, M7 and M8 with killing legs | plan:167-168, :183-185 |
| S3 | Closed. No structural-header refusal remains (A11 renders), and the HLD 10 sentence is conditional on Q-F329-3 | plan:163, :217 |
| N1 to N4 | Closed | plan:22, :53, :156 |

## Ruling on A12

**Finding.** The refusal is an allowance shortfall in the scoped operation's normalized-output ledger, not a membership check. Tracing X8 on revision 3, the refusal is raised by `WordOperationWork::reserve_source_publication_copy` (`crates/rdocx-oxml/src/text.rs:4153-4189`), called from `ScopedWordOperation::repeat_source` (`rdocx-oxml/src/document.rs:8408-8455`) during the expanded-owner format replay of a copied header (`template.f329r3.rs:2995`, `replay_program_blocks` at `:1903`). The ledger holds 76 bytes of Field allowance, the template header's own `fldSimple`. The first repeat of that 76-byte interval spends it. The copy's repeat finds `added 0`, because its Field bytes trace to no original physical piece, and `emitted + bytes > allowance` sets the sticky refusal. The same happens with one item, so it is not a per-copy budget that runs out at the second copy: any copy's Field in a re-serialized paragraph is uncredited. `field.f329r3b.rs`, which carries the fragment-read header source onto the copy through `apply_fragment_xml_edits` as notes do, gives the same `added 0`. I also confirmed that the header's scoped source does reach the fragment read: `DocumentFragment::from_part_source` puts `/word/header1.xml` into `TemplateFragmentSources.related` (`document.rs:1548-1559`), so the missing credit is not a missing source.

**Why copied notes pass.** The probe's `N1-note-scalar-same-paragraph`, a copied footnote whose paragraph holds `{{ title }}` beside a REF to the renamed range bookmark, renders 5 on both trees. Traced, its first repeat finds `added 76` and the ledger holds 18,752 bytes, later 37,352. Notes are frozen at ingress as current model paragraphs (`template.rs:2565-2571` passes every footnote paragraph to `with_template_word_inputs`), which credits their work. Headers and footers have no persistent paragraph model in `Document` to freeze, and a copied header part does not exist at ingress. So no lever inside `rdocx` gives a copied header the credit a copied note gets.

**Ruling.** The drafter is right that clearing A12 needs an `rdocx-oxml` admission change, and right to keep it out of F-X329's scope unless the user wants F-X329 to grow into `rdocx-oxml`. Two rdocx-only routes exist and I recommend neither. Formatting the template header once and deriving each copy's bytes by applying its rename map would bypass the scoped ledger for copied content and would give copies the origin's formatter result instead of their own call, contradicting A10 and HLD 10's one callback per scalar occurrence. Formatting copies through an unscoped raw path would opt copied stories out of the resource admission that every other template owner is under. Both are policy changes at least as large as the admission change.

**What a separate story must change**, for the INT to put to the user:

1. `WordOperationWork` (`rdocx-oxml/src/text.rs`) gains a credit for a template-copied story part: when a header or footer part is created by template range expansion as a copy of a part whose Field intervals were admitted, each copied Field interval is credited from the origin's admitted interval, once per copy, plus the bytes a rename adds inside it. A crate-public operation on `ScopedWordOperation` records the origin and copy pair, called by the importer when F-X318 Rule 1 copies a header or footer under `for_template_repeat`.
2. A Field interval in a copy that does not derive from an admitted origin interval still refuses, and the refusal message stays the existing one.
3. The bound stays proportional to input: total copy credit is at most the origin's admitted Field bytes times the number of copies the expansion actually publishes, plus the rename deltas.
4. Tests in `rdocx-oxml` for one and several copies, a lengthening and a shortening rename, an unadmitted Field refused, and the sticky refusal after a failed reservation. In `rdocx`, A12 flips from refusal to render on the versioned, legacy, formatter and `loop-only` routes, each copy resolving its REF and showing `TITLE`, with the formatter calling each copy at its own location.
5. It depends on F-X329 and should be sequenced with F-X331, which also changes how the range copies' references resolve.

If the user wants it in this sprint, option C of Q-F329-3 with that story registered now is the route. Until it lands, A12 should refuse with a template error naming the cause, "a copied header or footer paragraph holds a scalar beside a renamed field", rather than the internal `Oxml` message, with the HLD 10 sentence of plan:217. A12's row currently pins the internal message (plan:164).

## Smells

### S1, reuse of an equal header is nondeterministic when two destination parts are byte-equal
`crates/rdocx/src/field.rs:6990-7020` (e3ffa6c9, `:7001-7031` at dcb5a909), `crates/oxml-opc/src/package.rs:253`, `DESIGN/F-X329-design.md:38`, `:172`

`equivalent_fragment_leaf_part` returns the first destination part whose bytes equal the source part, iterating `OpcPackage::parts`, a `HashMap`. When two relationship-free headers are byte-equal, the reused target depends on per-process hash order. I observed it on the predecessor: in X6 and X7 the default and first headers carry the same REF paragraph, and the range copies' references name `headerFirst1.xml` in `DESIGN/logs/r3-fx329-base-run3.log` but `header1.xml` in my rerun of the same binary. Revision 3 avoids it in those legs only because it copies headers that reference `Loop`. Any shared header that is byte-equal to another header, a plain "Company" default and first header for example, still reuses whichever part the hash order yields, so saved bytes differ between runs, on template expansion and on `import_fragment`. F-X329 edits this function and its predicate. Make the choice deterministic, preferring the part with the source's own name and otherwise the lowest part name, and add a leg with two byte-equal shared headers run twice. Also record that the predecessor RED for A13 and A14 X7 is stable in kind but not in which part the copies name.

### S2, the renamed-name set includes names the copy does not rename
`DESIGN/F-X329-design.md:79-90`, `DESIGN/proto/field.f329r3.rs:6451-6476`

`renamed_names` collects bookmark names from the fragment's main part and from its whole footnotes, endnotes and comments parts. The fragment package is a copy of the template package (`DocumentFragment::from_part_source`), so those parts hold every note and comment of the template, not only those the range carries. A header that references a bookmark defined in a note or comment outside the range is then copied though the copies rename nothing it uses, the pass 1 D2 class in a narrower shape. Build the set from the selected content and the notes and comments the import actually copies, or from the importer's own rename map, and add a leg with a header referencing a bookmark in a footnote outside the range. By source, not run.

## Nitpicks

- `DESIGN/F-X329-design.md:20`, `:116`, `:248`, `:258`. Q-F329-5 is answered: F-X331 under Q-S961-INT-41, after F-X329. State that F-X331 is expected to change A1's final-section expectation and possibly the copy predicate, so its plan rebases on this one.
- `DESIGN/F-X329-design.md:145`, `:166`. F-X327 is integrated (40103978 in dcb5a909), so "until F-X327 integrates" is now spent. On the composed tree X6's expectation is X7's (see Runs), which A14 can state outright.
- `DESIGN/F-X329-design.md:183`. M6 also changes A9, X4, X5, X6 and X7 (`r3-fx329-mutant-M6-skip-without-owner-check.log`). Say "RED in every leg whose template header a section outside the range still names".
- `DESIGN/F-X329-design.md:22`, `:26`. Re-pin to dcb5a909 with the `field.rs` shift above.

## Not found

- Confinement. `for_template_repeat` is the only setter of the bit, `rename_all` and `reuse_equivalent` leave it false, every non-template importer caller discards the copy list, and F-X318 A7 passes in the recorded controls (`r3-f329-proto-controls-integration.outcomes` equal to `f329-base-controls-integration.outcomes`).
- Return count and formatter. X8b returns 5 on three routes and the formatter calls `header1-merge-1.xml`, `header1-merge-2.xml`, then `header1.xml`, as plan:103 states.
- Correct sharing. Y1, Y2, Y6, Y3 and Z1 are byte-equal to the predecessor in every package part.
- Atomicity. Every refusal leg reports the document unchanged, including the four A12 routes.
- Hash harness. `r3-f329-proto-hash-harness.log` matched 49 entries with the three source hashes recorded.

Verdict: revise
