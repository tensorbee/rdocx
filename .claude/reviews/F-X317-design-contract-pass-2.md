# F-X317 design contract review, pass 2

Independent review of revision 2 of `F-X317-design.md` in this directory (sha256 0a762a4d). Revision 1 is kept as `F-X317-design.rev1.md` (sha256 dc8c05fa). Pass 1 is `F-X317-design-contract-pass-1.md`. Reviewed on canonical `sprint/s96.1` at 96e42fe3 under AGENTS.md "Review tasks" and `.claude/commands/design.md`, "Design validation before approval" and "Contract closure pass". No build was run. Citations of the form `draft:N` are lines of revision 2.

## Pin check

HEAD is still 96e42fe3, so every pin confirmed in pass 1 holds. The F-X314 worktree (`rdocx-s961-f-x314-claude`, branch `work/f-x314-claude` at 7f5f04e0) now holds the renamed helper as an uncommitted edit: `fn escape_attribute_value` at `crates/rpptx/src/lib.rs:21396`, callers at `:21449` and `:21451`, body identical to draft:61-66. `escape_custom_property_attribute` no longer appears there. The fixed-string count of `.replace('\t', "&#9;")` in `crates/rpptx/src/lib.rs` is 0 at HEAD and 1 in that worktree, so the draft:85 check is well formed and passes on the provider today. F-X314's rpptx hunks are at `-21389` and `-21435` only, so the F-X317 product anchors `:8816-8848` and `:16556-16577` do not move, and the fx211c test anchor moves by 11.

## Pass 1 findings

| ID | Status | Evidence in revision 2 |
|---|---|---|
| D1 | Closed | draft:135-142 names fixtures F1 to F4 and builds each expected part with `replacen` or insertion as the fx211c test does. draft:142 forbids locating the tag by `>`. A1 (draft:146) pins F3's `name='{written}'` with `x:keep` and `x:name` unchanged, so the source quote is proven, and W6 is RED on F3 too (draft:188) |
| D2 | Closed | draft:82-86 and draft:239 fix the order by an INT decision. F-X317 depends on F-X314 (draft:6, draft:127), adds no function (draft:72, draft:221), and checks one definition, one body and four calls at claim, prepare and after integration (draft:84-85, draft:190, draft:218, draft:224). The rename is already present in the F-X314 worktree. F-X314's contract asks only for "a private escaper in that file" (`.claude/plans/F-X314-design.md:683`), so the rename changes no F-X314 contract |
| S1 | Closed | draft:151 restricts A6 to F1 and F2, whose value or insertion point starts at line 2, column 80, and excludes F3 and F4 |
| S2 | Closed | draft:152 pins `rpptx.PackageError` from `crates/rpptx-py/src/lib.rs:117-128`. The message comes from `error.to_string()` (`:130`), so it holds `U+0001` and `ppt/theme/theme1.xml` |
| N1 | Closed | draft:200 names `Presentation::set_theme_name` only and places the sentence after the paragraph's first sentence |
| N2 | Closed | draft:189 runs `cargo test -p rpptx --test integration custom_property_names` on the claim Base and the fixed source |
| N3 | Closed | draft:46, draft:157, draft:237-238 cite Q-S961-INT-13 and Q-S961-INT-26 |

## New findings

### Defects

None.

### Smells

None.

### Nitpicks

**N4, draft:84. The claim-time body check compares against a block that includes a doc comment the provider does not have.** "the body equals the block above" reads as the whole block at draft:57-66, whose `///` doc comment differs from F-X314's `//` comment ("the rule `oxml_core` custom property writing follows", worktree `crates/rpptx/src/lib.rs:21391-21394`). A literal claim check would stop on a comment difference. That comment also becomes too narrow once theme writers share the helper. Say "the function body" in draft:84. If the comment should cover both callers, either ask F-X314 to generalize it or let F-X317 edit it with no byte change.

**N5, draft:104, draft:206, draft:129. Wording left from revision 1.** The Consumer map row still says "Exact root start tag bytes", and Risk routing still says "A3's exact root tag". After D1 both are whole theme part comparisons. draft:129 says "Each `lib.rs` line moves by F-X314's insertion", but F-X314's rpptx hunks start at 21389, so only anchors after that line move, such as the fx211c test. The product anchors do not move.

**N6, draft:124, draft:202. When the INT updates HLD 14 is not stated.** The plan header says `F-X312, F-X314`, and the registered entry (`docs/hld/14-development-backlog.md:9423`) still says `F-X312`. `/start-feature` reads dependency readiness from the plan (`.claude/commands/start-feature.md:33-35`) and the checklist at draft:218 enforces F-X314 completion, so nothing breaks. Saying that the INT edit lands with plan approval keeps the registered entry and the approved plan in step.

## Items rechecked with no finding

- The two call sites and the shared `patch_theme_attribute`. `set_theme_color` and `set_theme_font` behaviour is unchanged.
- Byte stability of the reused body for every other character.
- Rejection of the timing.rs escaper.
- The declared refusal position delta: A6 on F1 and F2, `(2, 81)` and `(2, 87)` fixed, `(3, 2)` on the predecessor.
- Python `Theme.name` route and test placement.
- A1 to A8 and W1 to W6 discrimination with whole-part pins: W1 fails the LF, CR and CRLF reads, W2 the A2 reads, W3 the A1 reads, W4 the CRLF read, W5 the A3 byte pins, and W6 the written values on F1 to F4.
- Hash claim, HLD 10 and HLD 06 text, risk routing and semver.

## Verdict

Approvable. All seven pass 1 findings are closed. Pass 2 finds 0 Defects, 0 Smells and 3 Nitpicks (N4 to N6), none of which blocks approval. Applying N4 before the claim is recommended, because the claim-time check otherwise stops on a comment difference.
