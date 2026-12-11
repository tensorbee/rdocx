# F-X357 B1 test aspect, pass 1

**Reviewed:** Only the two newly appended aggregate test functions in canonical `.claude/scratch/F-X357-B1-test-review-freeze1-20261128`. Manifest `072a3a2e56a0b7d75ab0b6daa7e4b3cd4af3e3ad9f80f89907faf6a4c663a059`, all three members authenticated. After `54daf946f42b674923c4e3f7f75eb459557e0f9534a021af099b26a7e0d96288`, before `c877b7a8611f9982f67f99d65641bb7268279e600fa02aad262b43f7fc7d2782`. The 331,055-byte product prefix remains exactly `10c6f322db182b03d9e63127ce01f81f6bec0e09f039530be0c1a6b4cd3966e5`. Styles citations below refer to the frozen after-image.

**Verdict:** 2 test defects, 0 smells, 0 nitpicks. No product defect or executed RED is inferred.

## D1, property declaration oracle selects the styles-part root declaration

`styles.rs.after:17129` searches the entire selected document for the first occurrence of the expected declaration token. In the `same` case, the parent insertion and property declaration have identical lexical spelling, including a leading space and single quotes (`styles.rs.after:17041`). The `default` case has the same ambiguity at line 17071. Because the actual styles root precedes the property, the search selects that root's declaration rather than the actual property declaration.

The expected range at line 17130 and expected deletion at line 17133 therefore demand deletion from the destination context itself. B1 correctly offers only qualified unit/descendant declarations, not the full styles root. The test can report an apparent failure against correct product behavior. This conclusion follows from literal construction and document order, without running the code.

Locate the target inside the actual qualified property opening under the actual Style owner, with a checked unique physical correspondence and offset to the selected publication. Assert containment and exact token bytes there. Do not search the entire document or derive the expected target from the product's returned omission ranges. Keep the root's declaration and all other bytes literal.

## D2, oracles omit the actual provider-created Word closure declaration

The property aggregate requires its fragment to contain the entire original property literal at `styles.rs.after:17114`. That literal has no local Word binding (`styles.rs.after:17099`). The existing reader closes the captured property under its actual inherited Word namespace before preserving it: the Style Start-property branch invokes `raw_with_external_bindings` at line 4391. The immutable full-field product freeze `crates/rdocx-oxml/src/text.rs:31558` installs actually used external bindings. Its element-prefix census at line 31770 recognizes the property's `w` prefix, and the root writer adds the declaration at line 31925. These helpers predate B1.

The unchanged Style property-copy branch then preserves this closed source verbatim (`styles.rs.after:4068`). Consequently the original property literal is not the complete emitted fragment window. The assertion must qualify the actual provider output and its exact expected namespace closure, rather than presume the original ingress literal and conservative fragment are identical.

The same omitted closure matters to both range oracles. The Style-header aggregate constructs an ingress RPr without local `xmlns:w` whenever `children=true` (`styles.rs.after:16926`), then expects only the selected Style-header target or no range at line 16988. Its actual qualified RPr also carries the provider-created redundant Word declaration. The property aggregate likewise expects only its named q/default declaration or no range at line 17137. An eligible redundant RPr Word declaration remains independently in scope for B1, including cases where the named q declaration must be retained.

Qualify the actual conservative fragment/publication before comparison and independently enumerate all promised lexical deletions, including the provider's Word closure. Preserve every other byte and the intended q/default, shadow, entity, whitespace and Style-header discriminators. An explicit expected closed property and its checked physical occurrence are sufficient. Do not loosen range equality, ignore additional omissions or derive expected ranges from the planner. Keep attribution clear between existing namespace closure and B1 deletion.

## Other test aspects and limits

The authored cohort contains ten Style-header contexts, crossing five binding cases with presence/absence of property children, and ten property-scope contexts. The Style-header target search itself is correctly confined to the actual Style opening at line 16972. Both aggregates independently construct expected byte edits before calling the planner, preserve opaque/entity-bearing bytes, validate sorted bounded returned ranges, manually compact them and reopen through existing APIs. That manual compaction permits the same test suffix to compile against the pre-B1 surface without calling the new private compactor. The shown calls use APIs already present in the qualified pre-B1 product.

Semantic mismatches are accumulated and ultimately fail the aggregate. Premise failures remain ordinary assertions and would stop subsequent cases truthfully, rather than being converted to success or ignored. A completion marker denotes visited cases, not proof that the final failure list is empty. Actual campaign assessment must retain that distinction.

Neither aggregate has run in this review. No compilation, product output, OLD RED, fixed GREEN, twenty-case completion, full feature or final qualification is claimed. The ended product assessment remains applicable only to its exact frozen prefix. Later source/test changes need affected reconciliation.

Only this report was written. No source, plan, prep, compiler, product, target, UI, Source-provider or stopped-work operation occurred.

END. Review-only lease released.
