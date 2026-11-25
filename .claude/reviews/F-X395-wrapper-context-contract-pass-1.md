# F-X395, wrapper context contract, pass 1

**Reviewed**: The complete pending Q936 namespace-handoff appendix against current lower c6cc6942/production1 source, actual wrapper/placeholder/Native diagnostic consumers and existing generated-name policy. No namespace implementation or runtime was reviewed as complete.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. The finite receiver/caller direction is concrete, but writer preservation of absent bindings needs closure before adoption.

## D1, generated Word naming can bind a formerly unbound raw prefix

`.claude/plans/F-X395-design.md:321-325` seeds actual retained declarations and then selects the existing generated Word-name policy. The proposal correctly protects an explicitly foreign w binding, but it does not protect the meaningful absence of w in a complete source frame. Its mandatory contrasts at `:350-352` include the foreign case without the missing-preferred-prefix case.

Consider an actual Word paragraph reached through alias q, with q bound to Word, w absent, and an opaque raw candidate named w:smartTag. The proposed complete-frame getter at plan:301 correctly starts without a conventional w assumption and declines that unbound candidate. However, `generated_word_name` at `crates/rdocx-oxml/src/text.rs:645-682` chooses an existing alias only when w is explicitly bound to a foreign URI. When w is absent, it chooses w with declaration=true even if q already names Word. `generated_word_start_in` at `:695-742` installs that new binding on the generated owner. The paragraph emits its raw child bytes unchanged under that surviving root at `:22458-22475`.

Consequently seeding only declarations can preserve every recorded URI while changing this raw child's namespace meaning: formerly unbound w becomes Word, and reopened projection can traverse a wrapper that the original complete frame declined. This contradicts the proposed getter/writer agreement, nonpromotion and save/reopen stability. Namespace URI presence alone is insufficient. This is a source-supported contract counterexample, not an executed application result.

### Required bounded correction

Specify that complete-frame absence is a first-class writer constraint. Before publishing a root or modeled child that introduces a binding, check that it cannot change the resolved meaning of actual verbatim raw descendants, including raw candidates and their attributes. Keep explicit local declarations and shadows at their actual scopes. The same concern applies to an originally empty/unbound default namespace when a destination would otherwise supply a nonempty default.

Select an already real Word alias when that preserves the actual raw meanings, or retain the existing atomic refusal when a safe generated name/scope cannot be established. Do not invent a foreign w declaration, move declarations, rewrite the opaque child, or declare an absent raw prefix to be conventional Word. Merely changing a getter's default cannot fix its later writer meaning.

Add a missing-w qualified-paragraph case alongside the compatible local-alias positive and explicit foreign-w negative. Assert the pre-save decision, exact raw bytes, actual emitted expanded names, saved/reopened decision and model/package atomicity on refusal. Preserve the exact original14 Q936 inputs. This closes a shared namespace invariant rather than adding an unrelated foreign-interior feature or changing XML admission.

## Other contract aspects assessed

The current sole plan SHA256 is `923349b897aab2c258514b14b687970a0905ed3c584a410412aa48d41e2df5ae`. Its preceding approved prefix is byte identical to canonical `9ff4310f` plan SHA256 `e1bd19b68cd4ceca7023a78f37811ebba2ae8831f513206460c09da574a576a5`. Original A1-A9, Q934 and Q937 remain present, with the appendix explicitly pending independent approval.

The storage proposal reuses existing root metadata without changing public CT_P fields or exhaustive literals. Existing attribute-dependency records are distinguished from the proposed complete namespace-only frame. It requires complete actual paragraph scope, actual shadows, candidate capture before Word qualification, at most one complete read frame and explicit reconciliation with the existing conditional legacy frame. The decoder is shared across boundary recognition, accepted text, both projection modes and placeholder traversal. Authored/legacy fallback must remain its named conventional-only behavior when no complete frame exists. This does not grant an unchanged Field source or a registry identity.

First-declaration precedence, malformed-record decline, current raw-slot replacement and complete-frame removal are explicit. The existing root writer and namespace-only frame preservation through `drop_w14_paragraph_identities` are real affected consumers, not omitted metadata-only work. The plan requires maps/metadata alignment without an invented source map, exact wrapper bytes and physical path preservation. No implementation of those requirements is credited here.

The additive public doc-hidden receiver has a complete signature and Option semantics. Exact complete nonempty live member qualification via ptr::eq, excluding root metadata, copied equal vectors, foreign receiver slices and subslices is substantive current-model membership work. It does not claim Source provenance or lend a temporary returned paragraph. The old static helper retains its standalone behavior. New public declaration accounting, rustdoc, direct member/nonmember controls, compilation and final API/SemVer gates are explicitly due.

The four Native adapters have actual operands: EPUB's real extra_index/member at epub.rs:1142, MHTML's UnsupportedXml borrowed from ParagraphRef.inner at html.rs:1436, and direct member loops at rtf.rs:569 and odt.rs:710. The placeholder call at placeholder.rs:1986 has the same paragraph and actual raw member. Their exclusions, diagnostic order and opaque-versus-Word decision remain part of the proposal. A private scope decoder plus this one receiver avoids four independent guessed namespace policies. Their future compilation/execution is not inferred from source availability.

## Limits and return

No product, plan or status was changed. No compiler, runtime, helper, controller, executable or retired/held tree was accessed. This is an affected design assessment. Current source qualification, original wrapper failures, Q937's separate real error fallback and all A1-A9/current-cache/layout/raw/path/source/opaque obligations remain retained. No parser repair, namespace product grant or all-GREEN claim is made.

Only this canonical review file was written. Return to INT for the bounded absence-preservation amendment and independent affected successor. The review is ended.

## Smells

None found.

## Nitpicks

None found.
