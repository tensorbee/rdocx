# Q1218 reader-context repair readiness

## Disposition

New defects: 0. Smells: 0. Nitpicks: 0. Existing Q1218 remains open. This is read-only design preparation, not contract approval, implementation or runtime evidence. The Native8 failure and immutable source citations remain those of `F-X357-native8-section-runtime-pass-1.md`.

A distinct F-X399 reader story is appropriate. Recognizing previously omitted imported header/footer references changes ordinary typed model behavior. It is separate from F357's actual producer observation and selected namespace omission. The Q1216 authored-reference producer control cannot close imported-reader acceptance. No separate existing repair owner was identified in the bounded current registry/plan check.

## Concrete seam

The ordinary canonical PPr section consumer at `crates/rdocx-oxml/src/paragraph_properties.rs:967` passes its narrowed Word-prefix operand and separate full section owner bindings. The immutable Native8 equivalent is `paragraph_properties.rs:1118`. The former comes from `crates/rdocx-oxml/src/properties.rs:543`, which does not retain non-Word bindings.

The section reader at immutable `crates/rdocx-oxml/src/document.rs:11325` uses the richer numbering helper to derive child scope, but cannot recover a discarded ancestor relationship binding. Its header/footer lookup at `document.rs:11545` requires an encoded actual URI binding through `document.rs:14238`. Separate owner bindings are currently used for raw preservation and other section contexts, not this lookup. The ordinary Body-to-section consumer at canonical `document.rs:14342` already forwards a scope derived through the richer helper, so this is not a reason to broaden all property readers.

Existing concrete helpers are available: `crates/rdocx-oxml/src/numbering.rs:675` retains encoded URI bindings and applies local shadowing, `numbering.rs:667` recovers namespace pairs, and `numbering.rs:1640` merges actual local owner bindings. The existing namespace_binding and split_namespace_binding helpers use the same representation expected by attribute_in_namespace. No new public API, parser, trait or framework is needed.

The smallest design should select one boundary: enrich the section reader's actual input scope from its incoming prefix facts, full owner bindings and actual section-root local declarations, or construct that enriched operand at the PPr section branch. The sole design must choose and review the exact implementation. Preserve incoming bare Word aliases when no actual contrary binding exists. Actual owner, root and child declarations must override stale bare and encoded bindings for the same prefix. Reuse already decoded root/owner facts where possible. Do not globally replace properties::word_prefixes_at, hardcode r, infer namespace from a lexical prefix, or use consumer/destination bindings as read authority.

## Required tests and preservation

Use the original Native8 valid imported fixture as genuine predecessor evidence. The regression must assert actual imported header and footer type, ID and vector order before any setter or writer. Add independently expected cases for canonical r and a different relationship alias declared on sectPr, inherited from PPr/styles and declared directly on the reference child. Include default/first/even values and multiple references.

Negative partners must cover missing bindings, foreign same-local id, unqualified id, an actual local shadow of r or an alias, restoration outside that child's scope and a default relationship namespace that cannot qualify an unprefixed attribute. Existing parser admission and failure behavior decide malformed/duplicate cases, with no new acceptance policy inferred here. Include a correct Word alias beside a foreign lexical w binding, so namespace enrichment cannot widen Word-element selection.

Compare the actual public styles/PPr path with normal paragraph/main-document loading and the existing direct checked section-fragment reader at immutable `document.rs:11227`. Retain original raw root attributes, opaque children, namespace spelling/entity bytes, section change payload and schema order through ordinary serialization and reopen. Test both observed and None consumers where applicable without treating observation as permission. Verify actual references reach the normal consumer and target their original relationship IDs. Authoring HdrFtrRef values is a separate positive, not imported-reader proof.

Preserve actual mandatory reader errors and priority. Root/owner context must not be reparsed through a different model constructor, ordinary parser limits must remain, and no second Source read or new Source receipt is authorized. The section observer must record only genuine assignments and retain its existing error disposition.

## HLD and harness impact

The future sole design should name HLD04 for namespace/opaque source preservation, HLD10 for the existing imported section reader behavior, HLD12 for discriminating reader/context tests and HLD14 for the new story and ownership. HLD03 needs an edit only if its current architectural description is actually affected. This is a proposed work list, not an HLD change or new plan.

Previously omitted references can change reserialized XML and downstream header/footer ownership, so this is an intentional behavioral change with explicit expected deltas in its own labelled commit. Do not rerecord the 49 harness entries. An unexplained harness delta remains blocking. Local actual RED/GREEN, independent implementation microscope and scoped checks must precede integration. Final hash, Word/schema, installed and complete sprint gates remain pending. No runtime, compiler, target, source, tracker or plan operation occurred during this preparation.
