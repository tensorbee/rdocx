# F-X318, all default aspects, pass 1

**Reviewed**: the uncommitted working-tree diff of
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x318-claude`
(branch `work/f-x318-claude`, claim Base 5dde2616). `git diff` hashes to
sha256 454de9a5f60988b915b58135703f25c3969e954d4de392ada746f5cf4006adca,
equal to the custody `F-X318-impl.diff`. Five files, 1308 insertions and 27
deletions: `crates/rdocx/src/field.rs` (166 lines), `crates/rdocx/src/document.rs`
(6), `crates/rdocx/tests/integration_test.rs` (1134), `docs/hld/04-opc-and-packaging.md`
(23) and `docs/hld/10-bindings-spec.md` (6). Built files: `field.rs` d35cbe7a,
`document.rs` 52a34bd2, `integration_test.rs` f3535b5c.
**Contract**: `.claude/plans/F-X318-design.md` revision 4, approved at 18ef4367,
read in full with its INT approval section, and design contract passes 1 to 3.
**Verdict**: 0 defects, 1 smell, 4 nitpicks

## Reviewer runs

Own export (`git archive 5dde2616` plus the custody diff, sources hashed equal
to the worker) at `/private/tmp/s961-f318-mic1-export`, own target
`/private/tmp/s961-f318-mic1-target`, toolchain 1.97.1, `--locked --offline
--jobs 2`, `RUST_MIN_STACK=8388608`, oracle bin first on PATH. Both were
removed with `rm -r` after the runs.

- Fixed: `cargo test -p rdocx --test integration_test rich_merge_header_and_footer -- --nocapture`
  passes. All 72 printed legs equal the writer's `logs/fixed-green-run1.log`.
- Base: the same test with `field.rs` and `document.rs` restored to 5dde2616
  (39efd021, 0bba2cd6) fails at its single `assert_eq!`. 68 legs print, every one
  equal to the writer's `logs/base-red-run1.log` (68 of 68). 58 legs differ from
  the fixed outcomes and 9 fixed legs are absent because a refusing rich merge
  collapses to one leg. The controls hold on Base: A3 rich0 to rich2, A7, A13a
  and A13d rich legs equal, the A4 prefix `held [("ref", "Mark"), ("anchor", "Mark")]`
  and the A10 (a) body ownership `s0 body ref HdrMark own-header` present.
- Reviewer mutants, each applied to `field.rs` in the export, run, and
  restored to d35cbe7a with the hash checked:

| Mutant | Mutated sha256 | Result | RED legs |
|---|---|---|---|
| X1, drop the comment half of the companion loop (`field.rs:6700-6701`) | 71cd285d | RED | A13d sections, A13e region rich and sections, A13f import |
| X12, drop the note half (`field.rs:6689`) | e540c382 | RED | A13a sections, A13b region rich and sections, A13c import, A13g rich and sections |
| X2, patch footers but skip header parts in the patch loop (`field.rs:6734`) | 783d0446 | RED | 46 legs across A1, A2, A5, A6, A10 to A12, A14, A15 |
| X3, preserve the old companion id instead of the new (`field.rs:6715`) | 6aa6904b | RED | every A13 sections, region and import leg, A13g |
| X6, preserve the old header ids, `keys()` for `values()` (`field.rs:7595`) | 4ef61b62 | RED | A10ab sections, A10c both, A10d both, A14a and A14b sections, A15b sections |
| X4, overwrite instead of `or_insert` in the patch-loop join (`field.rs:6735-6740`) | a31d4144 | survives | none |
| X5, overwrite instead of `or_insert` in the allocation-loop join (`field.rs:6726-6731`) | b5061ede | survives | none |
| X7, pass `&[]` for `shared_stories` in the region branch only (`field.rs:5484`) | d0368d0a | survives | none |

- Probe, review only and not part of the diff: a template whose `Items` region
  holds the A3 `Mark` paragraph and a paragraph whose `w:pPr` holds the
  template's own `w:sectPr`, whose header carries `REF Mark \h`. One record with
  two rows. Fixed and Base: in both rich methods the template header still reads
  `REF Mark \h` and is byte-unchanged. Under X7: the template header reads
  `REF MailMerge1 \h`, `unchanged false`, in both methods. So X7 is an observable
  wrong behaviour that the shipped test does not reject (S1).
- Clippy with the `allow` at `field.rs:7576` removed: `cargo clippy -p rdocx --lib -- -D warnings`
  passes (N3).

The writer's controls were read rather than rerun: regression 66 and 66,
integration 13 plus 1 ignored against 14 plus 1 ignored, lib 16 and 16, and the
19 F-X316 digest lines equal (`diff logs/base-f316-digests.txt logs/fixed-f316-digests.txt`
is empty). Hash harness `49 entries match`, fmt and prose exit 0, clippy
`-p rdocx --all-targets --all-features -- -D warnings` exit 0, all from the
writer's `logs/`.

## Defects

None.

## Smells

### S1, the template-held header exclusion for region rows has no discriminator
`crates/rdocx/src/field.rs:5458`, `crates/rdocx/src/field.rs:5484`,
`crates/rdocx/tests/integration_test.rs:34250`

The plan promises that template-held headers and footers stay shared and keep
their bytes for section records and region rows alike (Consumer map row
"Template-held headers and footers are shared", Test matrix C3). The code does
this correctly in both places: the region branch computes `shared_stories`
from the region's template content at `field.rs:5458` and passes it at
`field.rs:5484`. The only fixture for the rule is A4, which is section mode
(`integration_test.rs:34250-34289`), and the writer's M4 drops the exclusion in
both callers at once, so it goes RED through A4 alone. Mutant X7 removes only
the region exclusion and the 72 legs stay GREEN, while the reviewer probe shows
the wrong result is real: a template section break inside a region makes every
row's remap rewrite the shared template header, which ends up naming row 1's
renamed bookmark (`REF MailMerge1 \h`) in both rich methods. Add a region leg to
the A4 fixture, for example the probe above through `both(..)`, so the region
exclusion is rejected on its own.

## Nitpicks

- `crates/rdocx/src/field.rs:6726-6731` and `:6735-6740`, the `or_insert`
  precedence that Rule 1 states for a name defined both in a copied part and
  elsewhere in the fragment ("the earlier definition keeps the key") has no
  leg, so X4 and X5 survive. The input repeats a bookmark name across stories,
  which Word does not produce, and no A-ID promises it. Record or add a leg.
- `docs/hld/04-opc-and-packaging.md:2194` runs to about 125 characters and
  `:2203` holds only "bookmarks, and the combined". `docs/hld/10-bindings-spec.md:1824`
  is a short line too. The surrounding paragraphs wrap near 80 columns. Reflow.
- `crates/rdocx/src/field.rs:7576`, `#[allow(clippy::type_complexity)]` on
  `allocate_copied_story` is not needed: clippy passes with it removed. The plan
  prescribed it to match `rich_shared_companions`, whose return does need it.
- `crates/rdocx/src/field.rs:7585`, the message "rich mail merge story part
  {part} is missing" is also reachable in name from `import_fragment` and
  building blocks. It is unreachable in practice, as the plan's Error order says,
  so this is wording only.

## Contract and deviations

- Product change equals the plan's Approach: the copy loop records fresh header
  and footer copies (`field.rs:6501-6515`), the companion loop preserves the new
  ids of note and comment bookmarks (`:6685-6717`), every copied part is
  allocated and joined before one patch each (`:6723-6746`),
  `allocate_copied_story` (`:7577`), `header_footer_part_names` (`:7539`),
  `patch_story_bookmark_names` (`:7549`), the Rule 2 loop (`:7632`), the new
  third value of `rich_shared_companions` and its second caller (`:5232`), and
  `DocumentIdentifiers::preserve_bookmark_id` (`document.rs:6348`). No change
  outside the plan.
- No P14 template leg. M3 is RED in A7 (writer `mutants/mutants.json`, one leg),
  which exercises the same fresh-copy guard (`field.rs:6501-6505`) under a reuse
  policy. Template repeat reaches that guard through the same importer with
  `reuse_equivalent`, and the plan's Test plan row for the new test lists A1 to
  A7 and A10 to A15 only. Adequate.
- No I3 probe leg. A13 covers notes and comments through rich, sections,
  region rows and `import_fragment`, plus the shared-id case A13 (g). X1 and X12
  show each half of the companion loop is rejected on its own, and X3 shows
  preserving the wrong id is rejected. M13 is adequately covered.
- HLD 04 carries the three edits the plan's HLD impact names: the new sentences
  after "rewrites main-body relationship ids to the new document scope.", the
  F-X319 region sentence gaining "header and footer parts,", and the section
  sentence gaining the same. HLD 10 carries the `import_fragment` sentences
  verbatim. HLD 14 is untouched, as the plan says.
- Semver: the only new item is `pub(crate) fn preserve_bookmark_id`
  (`document.rs:6348`). Every new `field.rs` function is private, and no public
  signature changed (`grep` of the diff for `pub` finds only that line). The
  Semver section holds.

## Not found

- **correctness**. Same-pass collisions: each copied part draws bookmark and
  drawing ids from the shared `DocumentIdentifiers` and names, control and
  non-visual ids from the shared `BodyIdentityState`, so two parts in one pass
  cannot collide. A part reached by two relationships is copied and freshened
  once, because the fresh-copy guard sees it present on the second relationship
  (`field.rs:6501-6505`) and `copy_fragment_part` dedups by `copied`. First-page
  and even headers are separate parts of the same relationship types and take
  the same branch, and Rule 2 discovery walks every reference of a section.
  Parts shared across sections dedup through `seen` in
  `referenced_header_footer_parts`. Repeated `import_fragment` is A5 (c), A10 (c),
  A13 (c) and (f), A15. Reserved ids: `canonicalize_bookmark_ids` starts from
  `preserved_bookmark_ids` (`document.rs:27445`), header ids are preserved at
  `field.rs:7595-7600` and companion ids at `:6710-6717`, X3 and X6 are RED.
  Annotation ids are freshened against every package part after earlier parts
  are written (`field.rs:6742-6745`), so two copies cannot share one.
  `w14:paraId`, `w:sdtPr/w:id`, `wp:docPr` and `pic:cNvPr` follow A11 and A12.
- **F-X319 interaction**. Region rows take Rule 2 through the same
  `remap_rich_record_companions`, whose record map keys are the row body's own
  defined names, all fresh, so the second rename cannot hit a header-defined
  name. A6 sections and A10 (d) cover rows inside section records.
- **panics**. `unwrap_fragment_companion` slices a buffer that always carries
  the wrapper. New parse calls return `Error::Other` rather than panic.
- **atomicity**. Every new step runs on the staging candidate before
  publication, and the template bytes are checked unchanged in every merge leg
  (`merged`).
- **ooxml**. Edits are attribute splices through `patch_body_identity_attributes`
  and `fragment_marker_id_edits`. No child order changes and no subtree is
  dropped.
- **structure**. No new trait, generic, crate, module, file or flag. The three
  new private functions each have one or two callers named in the plan.
- **tests**. The single `assert_eq!` over 72 `(leg, outcome)` pairs discriminates
  every A-ID: the reviewer Base run is RED in every leg the plan's Semantic
  predecessor RED names, and the writer's M1 to M15 are each RED in their
  listed legs. The surviving mutants are S1 and the first nitpick only.
