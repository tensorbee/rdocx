# F-X418, all, pass 1

**Reviewed**: working tree diff against `0212353ad03d1f928d7f302e2a0c917103d99c94` (15 files changed, 2309 insertions, 66 deletions)
**Verdict**: 2 defects, 1 smell, 0 nitpicks

## Defects

### D1, CLI thumbnail and render grid create output directories before validating output paths
`crates/rdocx-cli/src/commands.rs:2415` and `crates/rdocx-cli/src/commands.rs:2600`

Both `render` (under `--grid`) and `thumbnail` call `std::fs::create_dir_all` before calling `ensure_output_paths_allowed(&output_paths, file, force)?`. When output validation refuses because a destination already exists without `--force` or collides with the input path, the refused command leaves a newly created parent directory behind instead of failing with zero filesystem side effects. Move `ensure_output_paths_allowed` before `create_dir_all` in both paths.

### D2, lookahead_wraps charges out-of-flow framed paragraph height against the page flow budget
`crates/rdocx-layout/src/paginator.rs:3064`

In `Pager::lookahead_wraps`, `height += block.space_before() + block.content_height() + block.space_after()` executes before checking whether the paragraph carries `w:framePr`. Because framed body paragraphs are placed out of flow and never advance `cursor_y`, charging their height can trip `height > self.content_height` early and drop page-relative wraps declared by later blocks on the same page. Check whether a paragraph is framed before adding flow height.

## Smells

### S1, paragraph_cache_entry_bytes omits boxed CT_FramePr storage on ParagraphBlock
`crates/rdocx-layout/src/engine.rs:10220`

`paragraph_cache_entry_bytes` accounts for boxed and heap fields on `ParagraphBlock` (`borders`, `heading_text`, `reflow`, `anchored`) but does not include the new `block.frame: Option<Box<CT_FramePr>>` allocation and its owned strings and extra attributes. Account for `block.frame` in `paragraph_cache_entry_bytes` so cache memory accounting stays exact for framed body paragraphs.

## Nitpicks

None.

## Not found

- `panics`: checked all new production code in `oxml-chart`, `rdocx-layout`, `rdocx`, `rdocx-cli` and `rdocx-py`. Zero `unwrap`, `expect`, unchecked indexing or overflow paths on untrusted input.
- `ooxml`: checked chart raw `c:axId` preservation, combo `c:plotArea` byte preservation, `w:framePr` merge and `w:basedOn` TOC style resolution. Zero schema-order or dropped-subtree issues.
- `tests`: verified `fx418_*` tests cover A1 through A4 and C1 through C3, including negative controls for missing declared axes, body hyperlink preservation, invalid grid specifications and deterministic output.
- `structure`: verified no new traits, generics, wrappers, feature flags or files were introduced.
- `hygiene`: checked `git status`, `.claude/scratch/` and `/tmp`. No untracked ad hoc files, benchmark dumps or uncleaned temp paths remain, and CLI tests use RAII `TempWorkspace`.
