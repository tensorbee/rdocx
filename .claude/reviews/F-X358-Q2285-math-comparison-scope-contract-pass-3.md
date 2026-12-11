# F-X358, Q2285 Math comparison scope contract, pass 3

**Reviewed**: Sealed revision3 proposal, its normalization allocation policy, exact revision2 diff, actual frozen constructor and capture seats, locked quick-xml primary implementation and workspace feature configuration. This is an independent contract review, not a product implementation review.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Custody and selected authority

Read REVISION3/HANDOVER.md first. Authenticated all nine actual MANIFEST.json dictionary members and all 48 INPUT-PINS.json inputs. The manifest is 1201 bytes with SHA-256 47592ba17b0d60d646cc50a709756d0c7b1e57a38101ac33d12dfd990049da10. The proposal is 22058 bytes with SHA-256 62fe5fa9f4dcff4e00bfbcf75496ee9a3b00972b8c8e476ea4c4e7e96dec281d. The 10218-byte normalization policy has SHA-256 a7c957ab75bdae4635309a01ca80ebeb0104340bca43f5c299c95ee7370800cc.

P and N below mean REVISION3/PROPOSAL.md and REVISION3/NORMALIZATION-ALLOCATION-POLICY.md under .claude/scratch/F-X358-Source16-namespace-implementation-20261203/Q2285-MATH-COMPARISON-SCOPE. M and T mean that scope packet's immutable math.FROZEN.rs and text.FROZEN.rs. The exact capture_core.FROZEN.rs remains byte-identical to revision2. The independently computed proposal and test-matrix diffs agree with REPORT-DIFF.md. M1-M12 rows are byte-exact and M13-M16 are additive.

Read both earlier independent reports. Q2286 and Q2287's concrete namespace and selected-current repairs remain intact. Root selected the exact standard allocation exception in adc7b6 for separate assessment. This review assesses that explicit choice. It does not claim a fallible substitute exists or silently change a fixed-allocation exception into a variable one.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Q2290 normalization boundary

### Actual configuration and borrowed input

The four pinned primary files are the installed locked quick-xml0.41.0 attributes.rs, escape.rs, encoding.rs and Cargo.toml. All 28 actual workspace manifests authenticate and agree with PREFIX16B/TRACKED.CURRENT.json. Their parsed dependency and feature trees select no encoding or escape-html activation. Cargo.lock selects one quick-xml0.41.0 entry with only memchr, and the complete eleven-package reverse-dependent list matches the locked evidence. The source proof supports N:7, without claiming an unobserved future artifact feature union.

Attribute::decoded_and_normalized_value at quick-xml events/attributes.rs:205 selects the predefined resolver and depth one. At attributes.rs:256 the borrowed Attribute path calls decoder.decode directly. The separate owned-Attribute branch would call into_owned, which N:9 explicitly excludes. In the selected no-encoding path, encoding.rs:125 returns borrowed UTF8 after validation. The real attribute iterator supplies borrowed values. Therefore the selected input does not introduce a transcoding or owned-Attribute buffer before normalization.

N:7 also requires the applied execution gate to bind the actual effective feature selection. The proof does not assume that Cargo.lock alone proves features, or extend this bound to custom/HTML entity expansion or an encoding-enabled build. A changed union requires a revised proof.

### Successful and failed standard allocations

The concrete normalization algorithm at quick-xml escape.rs:622 returns borrowed input if there is no normalization character. At escape.rs:640 it otherwise starts one String with requested capacity equal to the actual input length. The selected XML1.0 whitespace replacement, five predefined entities and numeric character references do not expand UTF8 output beyond that input length. Numeric reference encoding uses a stack four-byte buffer at escape.rs:785. The proposal correctly bounds successful initialized length and initial requested capacity, rather than asserting allocator-exposed capacity equals the request.

The unknown-entity path at escape.rs:807 allocates pat.to_string while the normalization String is still live. N:11 and N:17 explicitly include that second standard variable allocation. The first error returns, so a single invocation does not accumulate multiple error-name Strings. ParseCharRefError at escape.rs:13 has no analogous variable String payload. N:17 correctly distinguishes the observable returned entity-name buffer from the failed internal normalization buffer, whose initialized prefix and capacity are not exposed. It forbids formatting the error into a further accounting String or inventing zero failed capacity.

N:19 accurately identifies ordinary infallible allocation APIs and their panic/abort limitation. It does not represent them as try_reserve Results or promise old-error priority after a panic/abort. P:85 narrowly selects this variable exception plus the separate disclosed fixed Arc allocation. All other new growable retained metadata and numeric schedules still require checked arithmetic and fallible reserves. This resolves Q2290's material contradiction without claiming recovery from a global allocation failure.

### Occurrences, lifetimes and work

N:21 names concrete new acquisition classes: descendant namespace declarations, selected expanded-identity MC/xsi attributes and otherwise-unacquired text-carrier residue. A value from another read is not prepaid data. The existing safety reader at M:3298 decodes xmlns:m only, so observing an escaped declaration on an opaque descendant is real new work. Old capture does not already pay for that normalization.

N:23 counts actual per-stage invocations and input bytes. Its analytical bounds of at most 2A calls and 2B submitted bytes require one designated full-root attribute walk plus at most one selected text-stage normalization per actual attribute. Repeated old validation reads remain old work, while new metadata is not reacquired at each recursive constructor. The future implementation must meter actual stage association and cannot use equal values to collapse repeated calls. These are bounds on the selected mechanism, not measurements or an admission allowance.

N:25 requires sequential temporaries and identifies the decoder/checked-retained-copy overlap. A genuine buffer move avoids a copy only when the real handback owns it, and then extends its actual retention. Exposed decoder capacity, retained capacity and opaque allocator overhead stay separate. No exact RSS peak is fabricated by summing those units. N:29 requires actual operation-local counts and observable payload/capacity, while explicitly leaving internal visits and failed buffer capacity unavailable.

### None and ordinary returning errors

N:31 and P:91 disclose initial and returned-read constructor costs even if publication collection is None. None still invokes no current/read comparator, numeric schedule, source snapshot or new handback. New metadata construction, layouts and clone handles remain real resource debt. They do not enter a Source allowance or become a publication charge retroactively.

N:19 and N:33 distinguish ordinary returned decoder errors from allocation panic/abort. Returned UTF8/XML/escape loss invalidates the observer while the old reader continues, preserving old public Results and partial-work prefixes. A successful owned normalization followed by a checked retained-copy failure remains distinguishable from decoder failure. No partial record can become authored-empty or install final state. The disclosed panic/abort exception is narrow and does not excuse changing ordinary old Result order.

## Retained namespace, current-value and ownership contract

The actual T:34482 projection still owns CapturedWordRaw bytes and physical frame before T:34569 drops that staging envelope. P:25 requires that genuine frame operand while retaining the old semantic binding operand. Standalone roots have a real closed outer boundary, while legacy private missing context remains Unknown. No semantic-prefix vector is promoted to a complete physical parent.

P:35-P:53 retain constructor-local sealed Arc/OnceLock evidence, actual event ancestry and co-owned child/carrier subviews. The data has no XML or source Arc and is not an identity registry or Source permission. Range descriptors must be checked against the existing captured buffer. The pinned capture law preserves actual Start/Empty payload and order, while the proposal expressly requires proper association across End/DocType normalization. Unknown or unsealed evidence cannot mean empty success. Moving an imported child retains its original metadata, rather than rewriting ancestry to its current location.

P:59-P:65 retain actual used-name and value-dependent namespace meaning. Inherited-to-local declaration changes may preserve meaning. Changed used bindings, misplaced sibling declarations, unresolved required use and reset/default differences remain discriminators. Unused bindings are not logical payload. The existing MC/xsi extraction owner remains the sole rule, with attribute-name/default distinctions intact. The comparator cannot replace required source/map/fact holds or copied/generated declaration proof.

P:69-P:81 retain all thirteen expression variants, current typed text/property values, MathArgument owners, current property owners, selected optional presence, matrix rows/cells and current wire selection. Preserved raw caches are not expected current text or modeled property oracles. Unknown attributes, children, duplicates and selected order remain required. The actual text-edge xml:space policy and replaced properties-owner behavior remain explicit, avoiding stale full-cache equality or wholesale residue omission.

The current sequence is projected from the actual writer selection rules, while the returned sequence comes from its real constructor input. Numeric schedules are checked and fallibly reserved only where needed, sorted in place with original ordinal tie-break and actual comparison work. No stable allocating metadata sort, second serialization, full Math clone or new Reader is selected. Ordinary PartialEq/Eq still compares exactly the old members, so metadata cannot change writer or parser selection indirectly.

The actual three parent roots remain rebuild, ordered normalization and revision refresh at P:31. They retain previous/current, written bytes and actual returned paragraph, including revision output-offset context. Selected typed Math axes shadow only their genuine dormant raw backup slots. All other raw slots, owner geometry, prior-source holds and final whole-prior retention remain separate mandatory obligations. No preexisting per-Math Ruby receipt is invented.

## Genuine controls and remaining gates

M1-M12 preserve inherited/local/Unknown/reset/sibling meaning, current text and property edits, replaced current owner, ordering/default/presence, all variants, early/late mismatch work, lexical capture, moved imported data, failure/old-error order, all three parent roots and None/resource behavior. The original 69 complete bodies, old Math assertions, maintained clients and 49 baselines remain required.

M13 adds the actual opaque descendant escaped declaration which reaches new standard normalization. M14 adds real expanded-identity MC/xsi normalized values, whitespace/default/shadow and borrowed-versus-owned observations. M15 separates actual unknown-entity error-prefix evidence from a later old error and forbids claims about unexposed failed capacity. M16 adds a genuine checked-copy-after-owned-decode fault with its healthy no-fault partner. Their constructor work is separate from later Some comparison work, and none claims a global allocator failure was recovered.

All sixteen cases are UNRUN. Source implementation, exact constructor subview/range association, real stage-count proof, applied independent review, complete affected controls and actual artifact feature binding remain required. Final Math-bearing construction/clone/RSS/timing, full current/read/own-hold, external client, provider and sprint gates are not closed by this contract verdict.

## Not found and handback

Correctness, contract, allocation/failure semantics, namespace representation, ownership/lifetime, test coverage and structure produced no additional finding in this bounded proposal. No approximate decoder, new parser, source credit, favorable missing-context rule, ordinary Result waiver or silent withdrawal of Q2286/Q2287 was found.

Return to Root for canonical adoption and a separate normal implementation grant. This pass wrote only this review file. No source, canonical, progress, tracker, compiler, runtime, process, target, formatter or held-tree action occurred. No implementation or acceptance result is predicted. END.
