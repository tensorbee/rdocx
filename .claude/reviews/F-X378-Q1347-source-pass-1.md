# F-X378 Q1347 Source10 foreign census, pass 1

**Reviewed**: one assertion block in the existing new relationship-free leaf test. Source9b7349a5f becomes Source10248ddccf02b9aab5ec66608a7fb994575f57e16603a16d94267910f4169a824f. Production, fixture, existing Word-only helper and all other test assertions remain exact.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in this affected source preflight. No successful compilation, baseline or sensitivity result is inferred.

## Independence and custody

Root authored this correction. I did not author it. Read HANDOVER first, followed by full before/after images, owned diff, CHECKS and manifest. Authenticated all6 payloads under manifest84cbdbbdbb98d5adbd34f2f1aff69ac2ed69d25ce9f0c7653a2647cf78419bec and handoverd61d01859e756f224b383286d6e39d46cdf7f4c444fd7198c3e93e888a7f7c55.

The before-image equals frozen Source9. Longest unchanged prefix/suffix localize the sole replacement inside f378_relationship_free_leaf_reuse_protects_old_users. All355 live source hashes match the new guard, with only document.rs changed from Source9. Field7a489a2e, Python and other354 sources remain exact, and the17-configuration snapshot is unchanged.

## Defects

None found.

## Smells

None found. The bounded inline census needs no new helper, module, API, source authority or production parser.

## Nitpicks

None found.

## Actual namespace and assertion meaning

The preserved helper at `.claude/scratch/F-X378-Q1347-source10-20261129/document-after.rs:61539` explicitly filters element namespace W_NS. Its attribute_uri parameter controls only attribute resolution. Passing the foreign URI could not make it select the fixture's foreign element. Source9's actual leaf BODY2 failed at that assertion with empty versus777, after its earlier real eligibility/map/no-edit observations. That failed epoch and unvisited later cells remain historical, not Source10 success or a meaningful kill.

The replacement at `.claude/scratch/F-X378-Q1347-source10-20261129/document-after.rs:63502` uses the existing NsReader and existing in-scope Namespace/ResolveResult types. Both Start and Empty events qualify only when local name is commentReference and the actual resolved element URI is urn:F378-leaf-opaque. Within that element, only an actual id attribute bound to the same foreign URI is collected. An unqualified, Word-bound, shadowed or unrelated element/attribute cannot satisfy this census. Attribute decoding uses the same existing XmlVersion/decoder API pattern as the unchanged helper. Buffer and event borrows stay local to each iteration.

The independently literal expected list remains exactly777. The adjacent qualified Word reference/range assertions, raw opaque entity atom, old-user bytes/relationship targets, physical part counts, MIME/root/own-rel checks and copied thread-parent graph remain untouched. The new census therefore checks the intended expanded name rather than relaxing the fixture to an empty result or changing the helper's existing Word domain.

## Qualification limits

Source10 still needs its fresh artifact-bound leaf catalogue/body. The separately reported Source9 work, old-prefix, original32 and strict-comments passes retain their Source9 identities. Neither this correction nor formatting transfers those outcomes to an unexecuted Source10 body. The same original M05/M07 operators require a qualified baseline and actual meaningful semantic outcomes, exact restoration and affected GREEN. Full LOCAL, working microscope, integration and all Source/resource/installed/Word/schema/hash/final gates remain due.

Only this review file was written. No source, evidence, plan, HLD, progress, status, Cargo, target or Word action was performed. END.
