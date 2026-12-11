# F-X285, microscope, round 27 candidate

**Reviewed**: /private/tmp/claude-501/s/460090609288/scratchpad/f285-candidate-r27.patch, sha256 260ee4ba4e34d6b7e7c975a64485486a5b5a59d7ba06c2ea95ddef0756b0cf9c, applied to d83b30367 in a fresh worktree /private/tmp/s961-mscope-r27. 13 files, 4383 insertions, 375 deletions. Before the worktree was removed, `git diff` there hashed to the same sha256, so every mutant was restored.
**Verdict**: 0 defects, 1 smell, 3 nitpicks

## Defects

None.

## Smells

### S1, the LF and CR halves of the new whitespace arm are unpinned
`crates/rdocx/src/document.rs:11523`, oracle shape at `crates/rdocx/src/comments.rs:9836`

The only whitespace shape in the tests is the TAB shape `xmlns:r="urn:x\ty"`. No test puts a literal LF or CR in a namespace declaration value.

- **Surviving mutant.** I changed the matcher to `matches!(byte, b'&' | b'\t')`, which drops `\n` and `\r`. All 36 related tests pass, including the oracle, the alias test, the outcomes test, A285-36/37/38 and the listing tests. Log: /private/tmp/claude-501/s/460090609288/scratchpad/r27mm/mut-no-lfcr.log.
- **The mutant is wrong behaviour.** Under the same mutant, I changed the oracle's TAB shape to CR LF: `xmlns:r="urn:x\r\ny"`. The oracle then fails in the unrelated header and own header owner placements. The parent read returns `Ok(())`, but the complete read refuses with "duplicate expanded root attribute `a`". That is exactly the r26 S2 fault for LF and CR. Log: /private/tmp/claude-501/s/460090609288/scratchpad/r27mm/mut-no-lfcr-crlf-shape.log.
- **Positive control.** With the candidate code unchanged and the CR LF shape in place, the oracle passes with the pinned counts (435, 126, 88, 38, 36). Log: /private/tmp/claude-501/s/460090609288/scratchpad/r27mm/orig-crlf-shape.log.

So an LF or CR shape, or a CR LF shape that covers both, is discriminating and costs nothing in the pins. The docs, CHANGELOG and plan claim the guard covers TAB, LF and CR, but only TAB is proven.

## Nitpicks

- `crates/rdocx/src/comments.rs:3763`: The from_prepared doc still lists the fallback conditions as "fails the shared admission check ... or holds a namespace declaration with an encoded value". Round 27 added the literal TAB, LF and CR case, which this list now omits. The list is stale.
- `crates/rdocx/src/document.rs:40407`: The story_range_paragraph_sources doc says the fallback happens when "a second tokenizer pass finds an entity or character reference in a namespace declaration's raw value". It omits TAB, LF and CR, so it is stale in the same way. The function doc at document.rs:11498 and the plan's I2 paragraph do say so.
- `crates/rdocx/src/document.rs:11524`: The byte prefilter `xml.iter().any(normalized)` now matches on LF and CR. Word-saved parts end their XML declaration with CR LF, so the prefilter almost never skips the second tokenizer pass on real input. The cost is one linear pass per story source on the reply path only, with no asymptotic change and no outcome change. The plan's phrase "a scan run only on a part that holds one of them" is accurate but suggests the pass is rare. Record only.

## Probes of the whitespace arm

**Normalization coverage.** I read quick-xml 0.41.0 `normalize_xml10_attribute_value` and `is_xml10_normalization_char`. The 1.0 path rewrites exactly `&`, TAB, LF, CR and CR LF. Every Word typed-read call site in rdocx and rdocx-oxml uses `XmlVersion::Implicit1_0`. The only `Explicit1_1` use is in redaction.rs, which is outside the reply path. quick-xml has no `encoding` feature in this workspace, so the decoder is UTF-8 only.

**No other aliasing path.** On the raw side, the NsReader resolver (`NamespaceResolver::add`, `resolve_prefix`) stores the raw value bytes, maps `xmlns:p=""` to Unknown and refuses rebinding of the reserved prefixes on raw bytes. The typed scope, `decoded_story_namespace_declaration` and `update_story_namespace_scope`, removes a prefix whose value is empty. Both sides therefore refuse an undeclared prefix as unbound. The `xml` prefix resolves through the shared `attribute_namespace` on both sides. I found no aliasing path besides `&` and TAB, LF or CR.

**Marker visibility (I2).** Whitespace cannot change marker visibility. W_NS holds no whitespace, so a value holding TAB, LF or CR equals W_NS neither raw nor normalized. The arm only aligns duplicate expanded attribute refusals.

**False fallback.** A fallback is the complete read, which gives the base outcome. Only replies reach it, because `parent.filter` evaluates its closure only when `parent` is Some. A false fallback therefore costs only time and changes no I1 to I4 outcome.

**Base check.** I ran the round 27 `fx285_reply_encoded_alias_reference_after_the_parent_still_refuses`, including its new default namespace case, on the base d83b30367 as a copied probe test. It passes there, so the base gives the same errors and leaves the package unchanged.

## Mutants run

The source was restored and checked with cmp after each mutant.

| Mutant | Result |
|---|---|
| Guard matcher without `\n` and `\r` | Survives the whole related set (S1) |
| Guard matcher without `\n` and `\r`, oracle shape changed to CR LF | Oracle fails, confirming S1 is a real gap |
| admit_story_xml checks only `Event::Start`, not `Event::Empty` | Killed. Four tests fail, and the oracle's relaxed count goes from 36 to 44 |

## Docs and citations

- **File and line citations.** I checked all 34 `crates/...:line` citations added to the plans, HLD and CHANGELOG against the tree, plus the bare citations in the I2 paragraph: 997, 1030, 1122, 1185, 11522 and 40413. Each points at the named item.
- **Plan self-citations.** Plan lines 153, 163, 180, 611 and 617, and F-X268 lines 769, 773, 775 and 1004, say what the record claims.
- **Oracle shape count.** The oracle makes 55 `add(` calls, and two of them sit in a loop that runs twice, for 57 shapes. That matches HLD 03, HLD 12, the backlog and A285-34. The pin (435, 126, 88, 38, 36) matches the plan and the record.

## Not found

| Aspect | What was checked |
|---|---|
| correctness | The whitespace arm, the reach and bounds helpers, admit_nested_flows, the from_prepared invariant, the leaf summary shortcut in `word_model_children_maxima` and `write_marked_admitted`. The caller runs `validate_resource_limits` first, so the body is already admitted. |
| contract | I1 to I4 against the arm |
| panics | None new on untrusted input. `namespace_of` slices only after `attribute_namespace` has found a `:` |
| ooxml | No serialization order change |
| structure | No new trait or generic. The hasher has a single consumer, with its rationale documented |

I did not re-report the accepted decisions. I did not read or run the five excluded tests. Both review worktrees were removed with `git worktree remove --force`.

**Verdict: NOT CLEAN**
