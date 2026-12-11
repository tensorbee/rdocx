# F-X285, microscope, round 26 candidate

**Reviewed**: /private/tmp/claude-501/s/460090609288/scratchpad/f285-candidate-r26.patch, sha256 0f1bb277977f969a03922892472f151eafe98b5382fb3581d968bb13f709e439. It was applied to a fresh detached worktree at d83b30367, /private/tmp/s961-mscope-r26. It has 13 files, 4336 insertions and 376 deletions. Product code is in rdocx-oxml document.rs and text.rs, and in rdocx document.rs and comments.rs. The rest is tests, the HLD, the two plans and CHANGELOG.md. After every probe and mutant the source was restored, and `git diff | shasum -a 256` matched the patch hash again.

**Verdict**: 0 defects, 2 smells, 1 nitpick

## Defects

None found.

## Smells

### S1, the encoded default namespace half of the I2 reference check is unpinned, and removing it breaks I1
`crates/rdocx/src/document.rs:11524`

`story_source_needs_complete_read` sends the reply to the complete read when a namespace declaration's raw value holds `&`. It does this for both `xmlns` and `xmlns:*`. Only the prefixed half has a discriminating test: fx285_reply_encoded_alias_reference_after_the_parent_still_refuses uses `xmlns:q` only.

Mutant `(key == b"xmlns" || key.starts_with(b"xmlns:"))` changed to `(key.starts_with(b"xmlns:"))`. It passes all 47 reply tests in comments.rs and document.rs (46 passed, 1 ignored), including the differential oracle fx285_reply_parent_read_matches_the_complete_read_on_mutated_paragraphs. The test list is /private/tmp/claude-501/s/460090609288/scratchpad/r26mm/reply-tests.txt and the log is r26mm/no-default-amp-all.log.

The mutant is not equivalent. Probe /private/tmp/claude-501/s/460090609288/scratchpad/r26-probe3.rs puts the parent in a header and appends a header paragraph after it, `<w:p><w:r><commentReference xmlns="http://schemas.openxmlformats.org/wordprocessingml/200&#54;/main" w:id="ROOT"/></w:r></w:p>`. Patch as given: the reply refuses with `comment id 0 has no range to reply to`, the same as the complete read. Under the mutant the raw scan does not see the second reference, the bounds exclude it, and the reply returns Ok(1). That is a second reference to the parent which no longer refuses, so I1 and I2 break.

Fix: add the default namespace form of the encoded alias test, or extend its decoy matrix with it. Add the shape to the oracle's guard class too.

### S2, the docs and CHANGELOG say the admission pass plus the reference check covers every duplicate expanded name. Whitespace normalization defeats that with no `&`
`crates/rdocx-oxml/src/text.rs:1017`, `crates/rdocx/src/document.rs:11509`, `CHANGELOG.md:520`, `docs/hld/03-architecture.md:3345`, `.claude/plans/F-X285-design.md:611` and `.claude/plans/F-X285-design.md:639`

The typed read decodes and normalizes namespace declaration values with `decoded_and_normalized_value`, in raw_namespace_declarations at text.rs:32076. Attribute value normalization turns a literal TAB, LF or CR into a space. `admit_story_xml` resolves prefixes through `NsReader`, which binds the raw value. So `xmlns:q="urn:x y"` and `xmlns:r="urn:x<TAB>y"` give two expanded names in the pass and one in the typed read. No reference is involved, so the `&` check in story_source_needs_complete_read does not fire.

Probe /private/tmp/claude-501/s/460090609288/scratchpad/r26-probe1.rs appends `<w:p xmlns:q="urn:x y" xmlns:r="urn:x&#9;y" q:a="1" r:a="1">` to an unrelated header, with a literal TAB rather than the reference. Results:
- `admit_story_xml` returns Ok(()).
- Native open admits the package.
- `comment_anchor` and the complete reply read refuse with `duplicate expanded root attribute `a``.
- The parent read reply succeeds, saves and reopens. A literal LF gives the same result.
- The same paragraph inside the bounds already fails native open, so inside-bounds I1 holds.

I1 to I4 are not broken. This is an outside-bounds relaxation, and marker visibility is unaffected because no normalized value can equal the Word URI. The written claims are wrong, though:
- The admit_story_xml doc (text.rs:1017 to 1026) presents references as the only divergence, and says pairing with the reference check gives "every refusal of the typed read".
- The story_source_needs_complete_read doc (document.rs:11507 to 11514) says the pass refuses "a second attribute with the same expanded name".
- The CHANGELOG compatibility entry (line 520) says the reply goes to the complete read and "refuses exactly as before" on "a second attribute with the same expanded name". This input is a counterexample: the base refuses and the candidate succeeds.
- HLD 03 line 3345 makes the same claim.
- Plan line 611 says the reference check "covers that case".
- The plan's outcome table row for faults the admission check refuses (line 639) lists "a duplicate expanded attribute" as "Anywhere | Identical, by the complete read". The whitespace variant belongs in the first row, the relaxed class.

Fix either side:
- Qualify each statement: duplicates are compared on raw declaration values, so values that differ only by whitespace the typed read normalizes are admitted outside the bounds.
- Or widen the reference check to declaration values holding TAB, LF or CR. That makes the statements true, and the oracle would gain the shape.

## Nitpicks

- `crates/rdocx/src/document.rs:39306`. The `source_removal.is_empty()` conjunct in the `reused` filter of comment_move_source_with_namespaces is unreachable defence today. The only caller that passes `Some(namespace)` is anchor_story_range from the reply, and it always passes `&[]`. Removing it changes no outcome today, by inspection. It was not run as a mutant. It is harmless, but the comment above it says nothing about why it is kept.

## Mutants run on this tree

Each mutant was applied with r26mut.sh, and the source was restored and compared afterwards. Logs are in /private/tmp/claude-501/s/460090609288/scratchpad/r26mm/.

| Mutant | Tests | Result |
|---|---|---|
| Leaf summary forced to (0, 0) in word_model_children_maxima | rdocx-oxml lib, 1543 tests | Killed, model_maxima_keep_independent_limits_sibling_reset_and_early_refusal |
| namespace_restored_main_source_from always reuses the original spans | 5 named | Killed by 3 |
| parent_marker_starts drops Endnote | 47 reply tests | Killed, the footnote or endnote test |
| parent_marker_starts drops Comment | 47 reply tests | Killed, the oracle and two count tests |
| admit_story_xml drops admit_story_event | 47 reply tests | Killed, the oracle |
| Reference check drops the default `xmlns` key | 47 reply tests | **Survives**, S1 |
| admit_story_xml drops its UTF-8 check | 47 reply tests | Killed by 2 |
| hyperlink_owner_parent_bindings replay drops `retain` | fx397 | Survives. It is equivalent for lookups, because inherited_namespace takes the last binding, so it is not reported |

## Not found

- **correctness**:
  - The leaf shortcut equals the omitted Finish.
  - write_marked_admitted follows validate_resource_limits on every path.
  - The hyperlink scope replay is equivalent to the base per-element copy, for order, values and errors.
  - The RootAttributePlan refactor keeps the base error order and the order of value prefixes.
  - repeats_expanded_name moves into the set correctly.
  - The `break` in project can only fire after the parent's last marker paragraph in its flow.
  - reply_boundary skipping valueless paragraphs is backed by the raw inventory count.
  - Hint cursors are per cell owner for cells and sequential for direct body paragraphs, which a reached body owner always lists.
  - The reuse of MainNamespaceAuthority is keyed on Arc identity and an empty removal.
  - replay_nested_namespace_declarations_with_spans gets the complete span list of the same bytes.
- **contract**:
  - Non-reply consumers pass None or Complete, and every new branch is gated on a parent. The guard pass is skipped for parent None.
  - Q4354 has no code change.
- **panics**: none new in product code. The `expect` at comments.rs:3898 predates the patch.
- **ooxml**: no writer child order changes.
- **structure**:
  - OwnerKeyHasher, AnchorReadScope, StoryRangeSources and MainNamespaceAuthority each reduce cases or carry data.
  - No new trait, generic or feature.
- **docs**: every line citation in the added plan, HLD and CHANGELOG text was checked mechanically against the tree, and all resolve. No code or test comment names a review round.
- **I3**: rechecked on the S2 probe. The relaxed reply saves and reopens natively.
- **Public writer proof**: a probe with a run root `i:type="missing:Type"`, where only the Publication writer refuses, still refuses the reply with the base error, because the reply's own flush runs that writer first. So skipping to_xml in main_writer_is_public changed no outcome there.

**Verdict line: NOT CLEAN**
