# F-X398 contract review, pass 1

**Reviewed**: Sole DRAFT plan at ad5c13d4, SHA256 `41b8abe146ee6adea4f3e46b2f08108aeb3c588235f8c07035477a57453521e6`. Canonical comparison `66fb066028b06d4ef401822bc1fdca644da251638745820f1a6978d7fe859d71` and Native document `e6fc3623b5c17ced72e950fd6bf94998f644902c242ae56fb8699cc95a184412` match its pins. Read the complete plan, relevant producers/callers and ended canonical-cohort source/runtime reviews. No new execution or prototype.

**Verdict**: 2 contract defects, 0 smells, 0 nitpicks. The required custody and local-completeness conditions are appropriate, but their concrete producer/analyzer handoffs are not yet closed for implementation approval. Neither finding changes A1-A8 or attributes another product failure.

## D1, the required post-tracking hyperlink/run ledger has no concrete producer or callable handoff

Plan `.claude/plans/F-X398-design.md:67` supplies five helper operands, and `:82` requires matching through the publisher's preserved physical child/run ledger. None of those operands is an emitted ledger, and the selected existing publishers do not return one.

`crates/rdocx/src/comparison.rs:19056` computes modeled run spans before tracking and before its reverse run-source replacements. It returns only the final String at `:19089`. `crates/rdocx/src/revision.rs:1231` likewise returns only String. Its actual frame at `:1237` is private traversal state, not transported input-run/hyperlink correspondence. That publisher copies a hyperlink header and wraps CURRENT groups beneath it at `:1353`, changing the run-parent structure.

The existing correlator cannot simply be applied to that final tracked image. `comparison.rs:26002` admits direct paragraph runs and direct hyperlink runs at fixed depths, so generated ins/del parents exclude those wrapped runs. `:26058` also handles actual shared Field coverage with whole physical spans and zero-length continuation slots at `:26075`, and split complex Field owners at `:26115`. A unique same-owner paragraph pointer does not by itself establish which emitted physical envelope owns each original HyperlinkSpan interval through those transformations.

The raw owner/parent operand is otherwise available: `SourceSnapshots.roots` captures the physical body member and actual parent at `comparison.rs:11114`, while closed paragraph transport and RunSource records are separate at `:11129` and `:11343`. The draft correctly rejects the frame-wide final input_role as per-owner authority and requires actual carried-side references at plan `:78` and `:100`. That does not supply the missing emitted correspondence.

Before approval, name the concrete bounded producer and transport for this ledger, or specify and source-prove an actual tracked-grammar correspondence algorithm that supplies the same physical facts. Bind source direct-envelope/run membership to the actual selected emitted slot without matching by label, old ID or equal value. Cover the ordinary TOC, shared/split Field spans, multiple/equal shells and the stated zero-run refusal boundary. State how the five-operand callable obtains those facts, and preserve the explicit synthetic Field-result exclusion using the real frame/occurrence data at `comparison.rs:10864` and `:22614`. This is closure of the selected mechanism, not a request for a new framework or public API.

## D2, the required MC/XSI and empty-default completeness analyzer is not supplied by the named closure utility

Plan `.claude/plans/F-X398-design.md:88` delegates child closure to the existing Native utility, and `:92` requires every used dependency, recognized MC/XSI value dependencies, unresolved-prefix refusal and explicit empty-default preservation. Those requirements need a concrete analysis step before the existing insertion producer can implement them.

Native `crates/rdocx/src/document.rs:16458` delegates to lower `close_content_fragment_namespaces`. Its actual `FragmentNamespaceClosure::read` at `crates/rdocx-oxml/src/document.rs:5264` examines the root's existing declarations and copies each missing caller-supplied binding at `:5315`. The public helper at `:5361` does not discover descendant dependencies, interpret QName-valued attributes, validate their meanings or manufacture a missing empty-default obligation.

The nearby Native discovery helper is also insufficient as that analyzer. `crates/rdocx/src/comparison.rs:3623` records element and attribute-name prefixes only. `:3648` adds a binding only if it already exists in the supplied external map. It neither scans MC/XSI attribute values nor independently establishes absence/default preservation or unresolved-prefix rejection. The existing recognized value policy is concrete, but its callable `root_attribute_value_prefixes` at `crates/rdocx-oxml/src/text.rs:788` is crate-private to the lower crate. No such lower API is selected by this draft.

Specify the bounded Native analyzer and its actual source/current-frame operands, including URI-qualified MC token lists, xsi:type's prefixed and unprefixed/default cases, local shadow precedence, unprefixed-attribute exemption and explicit empty-default insertion placement. State the before/after dependency comparison that makes closure a proof rather than merely a positive insertion call. Reuse the current closure utility as the substantive attribute emitter after those obligations are known, or explicitly reconcile any different callable choice. Do not promote conventional w, an unresolved prefix or an unused URI into a source fact. These are already promised conditions, not additional acceptance scope.

## Checked hooks, removal lemma and guard limits

The three proposed finalization locations are real. Body entries and owner-local leaves are complete before `comparison.rs:12604`. Cell output and per-entry leaves are complete before `:20011`. The block-control prefix is currently computed before later previous-mark mutations at `:20432`, so retaining actual slot indices and recomputing prefixes after finalization addresses a real coordinate hazard. Its final opening shift remains at `:20578`. Requiring selected Whole entries to have zero in-entry leaves avoids invalidating observations instead of silently discarding them. No additional offset finding is established.

The stated equal-inheritance removal predicate exists. `comparison.rs:12796` retains authored declarations and removes an unauthored declaration only when its decoded value equals the supplied destination binding. The outer main/story publishers at `:1455` and `:2664` add missing generated bindings. Subject to a genuinely established receiving scope and D2's complete local/absence proof, no separate contradiction in that conditional removal argument is demonstrated here. Enclosing source-root restoration is limited to its own opening at `:12073`, rather than recursively stripping the selected descendant.

This does not certify unchanged literal-guard success. The draft explicitly retains that deciding requirement at plan `:114`. The canonical-cohort evidence proves both L and R RED, not a repaired pending archive or lifecycle. No unavoidable significant closure delta has been established from source alone, and no signature normalization, expected-value change or reopened-only workaround is recommended.

The plan preserves A1-A8, both directions and resolution destinations, saved/reopened second comparison, authored/opaque/shadow contrasts, first-error and held-state atomicity, immutable49 baselines and named final integrated debt. It remains DRAFT, unclaimed and unapproved. F389 is correctly treated as an unintegrated reference rather than an available provider.

## Smells

None found.

## Nitpicks

None found.

Only this canonical review file was written. No source, plan, progress, status, Cargo, runtime, executable, held/retired tree or F397 author checkpoint was modified or executed. Return to INT. Review ended.
