# F-X349 implementation pass 1

**Reviewed**: full frozen seven-file feature diff against claimed Base `3b19904b2fabfdc0d60dd668deb91ebf8a1be499`, 3511 diff lines, 2872 insertions and 160 deletions.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. Review ended. No source was changed.

## Scope and custody

Read the complete current sole F349 plan, its A1-A7 and Q353-Q923 decisions, cited HLD field/cache/Markdown/preservation contracts, applicable microscope instructions and the sealed snapshot HANDOVER. Authenticated all ten ordinary members of active worker `.claude/scratch/F-X349-full-microscope-source-20261125`, manifest SHA-256 `2de98632234920317f1cd453bdd719edb77bd087bd7719d57b6c61ab6d2ce82c`. Read the entire `feature.diff`, production context, assertions and affected consumer routes. Used the fixed snapshots, not the author's temporary mutant source.

All source citations below refer to `fixed/` paths within that snapshot unless explicitly called unchanged. The fixed sources are lower `text.rs` f4e7d31c, HTML emitter 98c22895, Markdown 6ee2c335, HTML tests 2a81e801, Native document e6fc3623, regression 58e3b0e7 and HLD10 585a3cc2. No compiler, test, executable, historical controller or target artifact was queried or executed by this reviewer.

## Defects

### D1, HTML Field children cannot clear inherited outer run formatting

`crates/rdocx-html/src/emitter.rs:341-363`, `:403-418`, `:488-502`. Unchanged formatting policy: `crates/rdocx-html/src/css.rs:112-170` and `:182-199`. Contract: `.claude/plans/F-X349-design.md:85`.

The Field renderer must inherit outer properties and overlay accepted result-run properties. HTML instead opens the outer run's strong/emphasis/strike wrappers before dispatching the Field, then renders each result run independently inside them. An explicit child `bold: Some(false)` emits no child strong tag, but cannot cancel the already open outer strong element. The CSS helper supplies no reset for that false value. The same issue applies to explicit italic/strike clearing. The scalar-segment fallback is also still inside those outer wrappers.

A normal typed Field result run with bold false inside an outer bold Field run therefore remains visually bold in HTML. Markdown's `Marks::overlay` at `markdown.rs:722-735` correctly clears the inherited value, so the two new prepared consumers disagree. This is a source-established formatting defect, not a performed browser or runtime observation. Existing tests combine inherited code, positive marks and unformatted outer runs, but do not discriminate explicit clearing against a marked outer run.

Resolve effective properties before emitting the Field's child markup, with outer inheritance and explicit child override represented in one effective run or segment. Do not wrap the whole Field in an outer semantic tag that descendants must undo. Preserve ordinary surrounding run content, unspecified-property inheritance, true overrides, prepared and scalar/refused fallback behavior, code and hyperlink boundaries. Add bounded actual exporter controls for inherited true, child false and adjacent text, including both prepared and fallback paths, without changing ordinary Run policy.

### D2, HTML nested Field links do not receive the active paragraph hyperlink context

`crates/rdocx-html/src/emitter.rs:282-325`, `:403-414`, `:488-529`. Contract: `.claude/plans/F-X349-design.md:85-91`.

The paragraph renderer opens its actual outer hyperlink before calling `emit_run`. The new Field renderer does not receive that active link context and independently opens another anchor for a selected result-owner hyperlink. When a Field-bearing run is already within a paragraph hyperlink and its accepted result has its own relationship-backed link, the emitted source nests an inner anchor inside the active outer anchor. HTML anchors cannot carry another anchor, and browser repair can change the intended link boundary and target.

This is a concrete source composition error between two existing emitters. The current 120-row matrix qualifies inner hyperlinks with an unlinked outer paragraph run. It does not qualify this enclosing-link combination, and this review does not invent a successful parsed fixture or runtime result for it. F395's separate Simple-field metadata obligation is not discharged by this finding.

Carry the actual active outer link into Field emission and retain the existing paragraph-owned target when that wrapper already owns the content. Emit a selected inner target only when no enclosing target owns the emitted payload, preserving the existing deferred nonempty-output transition and escaping policy. Qualify the combination with a genuine current Field owner and actual enclosing paragraph hyperlink through the normal carrier. Assert one effective anchor layer, exact target and label, empty current children, no input mutation and the existing no-outer-link inner-href control. Do not suppress every Field link, flatten accepted result ownership or claim a hypothetical fixture passed.

## Correctness and contract assessment

The field-only Unicode helper covers exactly NoBreakHyphen, SoftHyphen and PositionalTab. The seven scoped content consumers and nine ordered-owner computations use it, while ordinary content text and literal offsets retain their existing policy. Simple ingress and accepted extraction no longer route repaired Field semantics through ordinary Run extraction. Typed soft-only selection preserves the Native visibility distinction. Ordered scalar replacement consumes only the three textual specials, emits the requested scalar once and retains symbols, properties, raw opaque children, markers and checked locked-child refusal.

Q905/Q907/Q908 source replacement uses concrete namespace-qualified special admission and immediate paired-end qualification through a cloned slice reader. Actual source reader advancement and old strict source-identity checks remain unchanged. Foreign lookalikes, opaque attributes, missing/invalid positional-tab metadata and nonempty paired content remain source-preserved. The tests distinguish modeled Empty specials from checked paired-source admission rather than pretending both parser representations are typed.

Q915 carries actual physical/accepted/tracked run ends from the existing hyperlink traversal through one private result and its sole parent merge. Each axis is rebased from its own pre-append parent counter. The exact 831-byte case, divergent revision/bookmark axes, zero/one/many physical runs and later-owner controls reject guessed or conflated positions. Q917's corrected reopen arrangements preserve actual emitted paragraphs under their original namespace parent.

Preparation captures current node displays before changing children, clones the root once, prepares cached children in postorder and preserves explicit parent scalar precedence. Failed preparation discards the clone. Accepted ordered owner selection and nonordered typed selection retain current authority, while semantic fallback uses current effective segments and does not infer special provenance from U+2011. Unwrapped DeletedText is excluded only in prepared Field rendering. The ordinary code/HTML policy remains separate.

Markdown keeps marked pieces until surrounding inline composition, carries reference lookahead through current Field semantics and handles Field dispatch before outer-code early return. Actual NoBreak kind and literal U+2011 remain distinct. Q918's output-based deferred Field links render each selected run once and retain whitespace, style-only, break and special output rather than guessing from text emptiness. D1 and D2 are the remaining HTML composition exceptions found in this pass.

## Consumer and test assessment

Reviewed lower cache/segments/owner publication, Native FieldRef and ordinary Run/paragraph/document text and visibility assertions, actual HTML/Markdown consumer tests, and the unchanged layout, comparison signature, RTF, EPUB and three ODT projected-text routes. Layout uses effective Field strings/segments and retains ordinary special-item counters. Comparison reads current Field segments. RTF/EPUB/ODT consume projected Field text rather than an independently changed mapping. No new binding API is introduced. Installed binding, CLI/WASM, native Office and complete final-suite claims remain final integrated obligations.

The lower tests preserve actual source kinds, ordinary controls, exact opaque bytes, requested scalar and reopen behavior. The 23 authority states and five cached-tree shapes cover child/parent/both, empty/current-equal, no-child/one/wide/deep and instruction-only exclusions. Native tests cover exact current characters, visibility, actual immutable held/fresh readers and source/save invariance, ordinary mutable text and split offsets. The Native regression's Simple RTF writer witness and actual import report retain the F396 divergence without treating missing soft hyphen as desirable or repaired.

Read and consumed the ended independent Q917/Q918 runtime and local-reader reports and their already authenticated packets. The 120 HTML lifecycle rows, eight payload-link controls, corrected lower promotion/control cases, restored 4642 composition cases, unchanged seven-character guard, exact 36 tab cases and four reader-context controls retain their finite scope. Original vectors and source/source-kind assertions are preserved. Actual independently packaged cmark is not executed here or replaced by a modeled classification.

Authenticated all 23 ordinary Q923 runtime members, manifest `6c5e5f9a62786b2c5d8525146da4c578cab1ef872846db4f254561b9ea9c82ba`, and joined its requests, source guards, fresh compiler record, positive catalogue and passing body. Its real parsed root/ordered child/Simple grandchild premises, exact locked-descendant error, preparation None, stale-root/current-child-derived fallback and no-mutation assertions now qualify. The former failed child-lock fixture remains failed evidence, not retroactive credit.

## Actual mutation evidence

Read the campaign HANDOVER and authenticated 305 evidence members under `F-X349-mutation-campaign-20261125`, manifest `4f8f4496f29f429c178110f33fb592181c479f81d9beb707199b0590455c0651`. Explicitly excluded the declared data-only executable `baseline/fixed-html-libtest` before any query or read. The manifest lists 306 members, so this review does not claim all 306 were authenticated.

Independently joined all fourteen credited literal recipes to the fixed snapshot, complete variant hashes, actual compiler-artifact records in raw build streams, positive exact catalogues, raw first semantic failures and seven-file restoration receipts. All fourteen qualified attempts build successfully and reach body exit 101. Initial M05 and M07 compiled survivors remain uncredited. Each stronger existing selector has its separately passing actual fixed baseline, then kills the unchanged same variant. No compile/setup failure is counted as a kill. M13 rejects stale stored root-scalar fallback, without claiming every stored segment getter differs. These controls do not prove allocation absence, universal reachability or every future fault class.

## Panics, OOXML, structure and remaining gates

No additional production panic, unchecked indexing, ownership, schema-order or opaque-source defect was found in the changed lower path. New production selection failures return None/fallback rather than asserting. Source spans, admission, checked normalization and source-identity guards remain authoritative. Tests' unwraps assert actual qualified fixture premises and retain first-frontier evidence.

No new public type/signature, trait, generic, crate, module, test binary or feature flag appears. The private helpers have concrete shipping consumers and existing module placement. No new structural smell or nitpick was found. The exact two HLD10 paragraphs describe current intended Field mappings, ownership and link output, rather than recording a change history.

Scoped gates were still being finalized when this pass began. Their later successful execution, where recorded, cannot close D1 or D2. Full external two-reader qualification, native/Word, workspace/hash and sprint final acceptance remain pending. F395/F396 obligations stay separate. This pass blocks the clean full-microscope conjunct until the two source findings are remediated and independently assessed. It neither marks LOCAL349 nor authorizes implementation, integration or final acceptance.
