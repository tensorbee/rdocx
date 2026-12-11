# F-X397 implementation microscope pass 1

**Reviewed**: full working feature against claim Base `dc84871f856fc21ef6b128b74e41875d9b4e45c2`, three files, 3033 added and 137 removed lines. The complete document snapshot is `d9b819c80d86c963ef55ecc120069edceb7d0e99cb096dce1668f1aba1075b0a`. HLD04 and HLD10 are included.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. END.

## Defects

### D1, finite revision grammar does not require id and author

`crates/rdocx/src/document.rs:4344`, `crates/rdocx/src/document.rs:4373`, `.claude/plans/F-X397-design.md:64`.

The new finite parser checks the namespace, spelling and value of each present ins/del attribute, but never checks that the required qualified Word id and author actually occurred. After the attribute loop it immediately records the meaning and accepts the frame. Thus an otherwise finite hyperlink containing `<w:ins><w:r><w:t>text</w:t></w:r></w:ins>`, or an ins/del with only one required attribute, can return Some from this correspondence parser. The same omission applies to Empty and paired revision forms. Duplicate checks do not establish required presence.

The approved bounded grammar explicitly requires one qualified integer id and one qualified author, with date optional. Missing attributes must make this finite fallback unavailable, preserving the original strict success or refusal. Accepting them broadens the new fallback domain beyond its reviewed contract. This is a source-proved parser contract defect, not a new observed public save result or a claim that lower admission has been bypassed.

Require the actual qualified id and author after their existing validation before accepting either revision event form. Keep the existing duplicate, namespace, value, nesting, source-shell and current-child checks. Add existing-carrier negative discriminators for missing id, missing author and foreign same-local substitutes, beside valid empty/nonempty ins/del controls. These tests must distinguish unavailable finite correspondence from changing the general parser or rejecting an existing strict success. Current tests exercise valid revisions and unsupported opaque content, but do not cover this required-presence distinction. See `crates/rdocx/src/document.rs:117325` and `crates/rdocx/src/document.rs:117438`.

## Smells

0.

## Nitpicks

0.

## Source and contract assessment

The reviewed implementation stays private to the existing Native document module. It adds no lower/public API, module, trait, generic framework or mode. The existing strict owner selection remains first. The finite branch requires complete source/candidate outer projection, source-peer ambiguity checks, unique current candidates, no duplicate selected owner, checked root attributes and identical current-child namespace meanings. Finite token exclusion uses same-owner physical ranges rather than removing every equal raw marker. See `crates/rdocx/src/document.rs:4502`, `:4862`, `:5254`, `:5564`, and `:5680`.

Root-name and all-attribute custody are distinct from child meaning. Effective parent requirements are earned only after the unmasked source/current relation, recomputed under the effective frame, and tested against every actual current peer. Local declarations retain precedence. Ordinary replay keeps exact relationship IDs. Query-only facts come from actual model assignments, the complete paired raw streams, fresh actual values, owner-local frame associations and regenerated query source facts. Opaque same-ID references remain outside the mask witness. No remap spelling, ID count or equal text supplies a missing counterpart. See `crates/rdocx/src/document.rs:4184`, `:5630`, `:27650`, `:27805`, `:27873`, `:28132`, and `:30174`.

The private query's complete value-flow boundary was checked against the approved Q945/Q951/Q952 contract, including unchanged Field/revision/raw operands and the actual authored-drawing filter. It does not become a Source or publication permission. Its finite refusal remains conservative for duplicate/unmatched query owners. No additional defect is recorded solely for explicitly pending applied-but-unemitted runtime evidence.

The source/output recipe retains actual current input ranges for child events. Q970 now writes validated retained shell metadata as existing Generated pieces, then admits and copies the complete assembled output at the existing final compose_sources boundary. It no longer tries to admit an isolated opening/closing as a complete Source. Existing source identity, range, sticky-refusal, count and final admission checks remain. No Source factory or old complete child-subtree copy appears. Failure returns before installing a replacement Source, and the preexisting consumed template source slot is not restored on error. The local recipe and source drop with the failed attempt. See `crates/rdocx/src/document.rs:5385`, `:5418`, `:5857`, `:5918`, `:6044`, and lower `crates/rdocx-oxml/src/document.rs:7358`, `:7405`, `:7628`, `:8410`, `:8476`.

Actual replay consumers examined include ordinary preflight, identifier preparation's optional-block and authoritative-full writer branches, final main serialization with ordinary or TemplateMainWriter output, comment movement, rich-comment namespace projection and current/proved edit preflight. Optional writer failure still reaches its authoritative writer, and replay invalidates stale block facts through the existing result conversion. Comment selected-marker and boundary postconditions are preserved. See `crates/rdocx/src/document.rs:30070` and the plan's concrete consumer census.

The finite parser's remaining parent transitions, property order, duplicate lexical/expanded attributes, XML text/reference handling, QName resolution, raw gaps and unknown-content exclusions were inspected. Physical ranges originate in actual parser positions and complete owner slices. No additional new panic or bounds defect was found in the reviewed callers. The necessary expect/index uses follow successful local selection or owned range construction. This is not a general malformed-XML or whole-repository audit.

HLD04 describes lexical shell custody, finite current children, actual source recipe, complete scoped admission and query-local facts. HLD10 preserves public signatures and the staged fail-closed boundary. These reflect implementation intent, without supplying pending external qualification.

## Actual evidence consumed

Authenticated the eight ordinary Q970 source-packet members under manifest `cd170b0555f9cd8a8df009b5e17e01eafaa3555fc951e49a7fd020f83eb6f186`. The immutable full fixed document governs this review, independent of any later temporary variant. No source was patched and no runtime was executed by this reviewer.

Authenticated and read the assertions, actual named outcomes and relevant raw streams for:

- Q963 runtime38, manifest `49c63eb00614bfba559ecd99c31993cd869033829063137cbeab42928ed96989`. Three actual bodies pass, including body/cell/control no-op and public text/bold edit, six real save/reopen/repeat lifecycles, exact q/z/x shell, current children and actual owner relationship type/target/External. The existing scoped declaration producer control also passes. Successful packages are asserted by the executed helper, not invented retained output artifacts.
- Q964-Q966 runtime61, manifest `fed77a2c0528a522a5f5476058f53b78bc7ce753f9219a479aa6b791909b63b3`. Five actual bodies pass: real sentinel inventory/query before and after public edit, deletion-only typed wrapper, actual public removal/collapsed retained revision, canonical raw-only childless link and compatible foreign-w shell with actual expanded child/property checks. These are distinct states, not one aggregate proxy.
- Scoped-typed runtime44, manifest `a1e9253bd1a65990f1a60bef609b4c41d593ab85ea361cfebcae3b278ffdf4cd`. The original actual Q970 body fails at scoped replay after ordinary/new-ID/source premises. Both separate comment consumers pass. The failed scoped output and repeat assertions remain unvisited in that epoch.
- Q970 runtime21, manifest `ff01a56738b852435575e6932023134857649b0b702a9c4301989632ea71f098`. Actual CHECK, fresh LIB, positive exact catalogue and the unchanged formerly failed body pass on d9. Raw completion follows exact ordinary/scoped bytes, qualified new-ID versus opaque old-ID inventory, installed actual output Source and real repeat equality. No assertion or input was changed by Q970.

Prior bounded affected source review `F-X397-q952-implementation-source-pass-1.md` and contract review `F-X397-q970-contract-pass-1.md` retain their exact narrower scope. Historical failed source/runtime epochs, earlier environment/zero-selector limits and the source-only versus executed distinction remain intact. Existing primitive/root/context/marker/query observations are reused only within their recorded applicability. Inert compiler descriptors and ordinary fixture data were read, no executable bytes or saved targets were accessed.

## Acceptance and pending scope

A1, A3 and A4 have the specific qualified original/public alias publication and current-child lifecycle observations above. A5 has actual zero, multiple distinct, deletion-only, collapsed, raw-only, local-shadow and atomic refusal coverage, but D1 leaves the finite revision grammar incomplete. A6 includes the actual query/ordinary/scoped producer paths and both shared comment consumers, with their exact source epochs. A7 retains the tested model/package/graph atomicity controls and normal public ownership constraints. These observations do not establish universal Native or binding behavior.

A2's unchanged original eighteen-case F389 comparison composition is still pending. The applied-but-unemitted typed-record rider remains explicitly unwitnessed and cannot be relabelled from the deletion-only or raw-only controls. The five meaningful mutation recipes are unapplied at this review's source checkpoint, and strict scoped gates, complete A8 reconciliation, clean affected review after D1, prepare/integration/LOCAL and final acceptance remain pending. Final integrated hash49/seven samples, complete suites, native Word/schema, public/installed language surfaces, hosted CI, SemVer/version, verify/sprint-review/close debt is unchanged.

Correctness, contract, panics, OOXML, tests and structure were all examined. D1 is the sole recorded defect. Zero findings in the other categories is not a feature-completion claim.
