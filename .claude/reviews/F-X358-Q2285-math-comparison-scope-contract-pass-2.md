# F-X358, Q2285 Math comparison scope contract, pass 2

**Reviewed**: the sealed revision2 proposal, its actual frozen Math and paragraph constructors, fixed safety reader, selected writers, capture implementation and revision current/read caller. This is a genuinely independent contract assessment, not an applied implementation review.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Custody and authority

Read HANDOVER.md first. Authenticated all six MANIFEST.json dictionary members and all ten INPUT-PINS.json inputs. The actual780-byte manifest SHA-256 is bcece6e034c3f6b78b69af4668e241035ba4b59618b99e02a9c99dc8256425d7. Handover2812 bytes is d9fe8cd04d168502a91fbbd7bf4bc1b01ac98c218cb56ff7f09a8b0f2d767035. Proposal21233 bytes is d05c3a646460aff513ff4c68cba9e803ca3138dd471127018792ece57e25c74b. The six members include the actual44051-byte capture_core.FROZEN.rs with digest1f5b74ce597a0c1c2500d395f99cc3dca3752743083ba9fa11e973147ca7062b.

P below is .claude/scratch/F-X358-Source16-namespace-implementation-20261203/Q2285-MATH-COMPARISON-SCOPE/REVISION2/PROPOSAL.md. M and T are the original packet's math.FROZEN.rs and text.FROZEN.rs, with pinned digests b32b5ac1 and d62b7c61. V is PREFIX16B/revision.FINAL.rs7c9f50a3. All source references are immutable packet inputs. Read the prior2-defect report and operative881ac canonical full-current, selected-cache, own-source-hold, work and None clauses. No moving product source was used.

For the one allocation finding, additionally read the installed locked quick-xml0.41.0 implementation. Cargo.lock:1453 selects that version. Its events/attributes.rs is117680 bytes SHA-256 c46448f11d7dba312e6ad2177dc31deab2ce51282e9f1e4069d3b35175c18518. Its escape.rs is123387 bytes SHA-256988fdcfe95d7087112aa3f6c90ca14773ff7a3b0f0d1d4d6a38599e14f93f40f. These additional code reads did not compile or execute the library.

## Defects

### Q-S961-INT-2290, new metadata normalization can allocate a growing String before the selected fallible storage boundary

Primary citation: .claude/scratch/F-X358-Source16-namespace-implementation-20261203/Q2285-MATH-COMPARISON-SCOPE/REVISION2/PROPOSAL.md:85.

P:85 requires all new Vec/String growth to be checked with try_reserve. It explicitly selects a standard fixed metadata Arc/OnceLock allocation exception. That fixed exception is honest and is not this finding. P:45-47 also adds complete namespace observation to an existing Math safety-reader traversal using RetainedNamespaceFrame operations, and P:89 requires the actual newly initialized UTF8/capacity work. The selected helper can allocate variable-sized decoder storage before its checked retained-string reserves.

The actual helper is frozen T:884. RetainedNamespaceFrame::opening calls decoded_and_normalized_value there. T:885 explicitly recognizes Cow::Owned and records its owned String. Only afterward do T:908-913 reserve checked prefix/value Strings. Successful later try_reserve cannot make the earlier decoder allocation fallible.

The locked decoder makes the distinction concrete. quick-xml0.41.0 events/attributes.rs:205 delegates to decoded_and_normalized_value_with at:256. That normalizes the decoded attribute and returns an owned result when replacements occur. Its escape.rs:622 normalize_attribute_value finds a normalization character and at:640 creates String::with_capacity(value.len()). This is an input-sized standard String allocation, not a try_reserve Result which can be caught as optional metadata loss. An escaped namespace value reaches it.

There is an actual old healthy constructor path where this work is new. Consider an ordinary standalone CT_OMath input with the standard Math URI substituted below:

```xml
<m:oMath xmlns:m="M_NS" xmlns:x="urn:outer"><x:opaque><x:leaf xmlns:y="urn:&#x79;" y:flag="ok"/></x:opaque></m:oMath>
```

M:54 runs the old depth and fixed-prefix checks, then M:2850 captures the opaque child. The existing fixed safety reader M:3315-3327 visits all Start/Empty events but decodes only xmlns:m. The opaque child stays raw because MathExpression::from_raw at M:369 and valid_expression_shape at M:2919 inspect its non-Math root and do not construct its descendants. M:3400 root_name returns at the first opening. Core capture447-583 preserves those borrowed event payloads without normalizing the descendant xmlns:y value. Consequently the old successful standalone path need not allocate a normalized y String. The new complete namespace observer does, through T:884. This remains a new ordinary None-construction cost even though the reused namespace helper already exists for other Word readers.

P:47 and P:93 correctly preserve ordinary decoding errors and old Result priority, but they do not select a policy for this variable allocation. Counting a Cow::Owned after it exists does not make its growth checked. Nor can an operation-local reserve fault demonstrate that the preceding library allocation failed gracefully. The same issue applies wherever new selected metadata decoding first produces an owned normalization buffer, rather than moving a buffer already produced by an old mandatory read.

Recommendation: select the exact acquisition and allocation policy before Math implementation. Reuse an actual already-produced decoded value where that particular old read owns one. For genuinely new normalization, identify a concrete fallible acquisition on the same existing event and shared normalization rule, or explicitly propose the exact additional standard variable decoder-allocation exception for independent assessment and Root adoption. Do not add a parser, another Reader, serializer, approximate XML decoder or successful-empty fallback. Keep old errors and results first, distinguish newly allocated normalization bytes/capacity from retained String copies and fixed Arc payload, and add the genuine escaped descendant declaration/value discriminator with separate None-construction and Some comparison work. Preserve all promised healthy local/inherited/current-edit cases. A fixed-Arc-only disclosure does not close this growing-buffer obligation.

Root reserved Q2290 for this confirmed finding. No additional finding ID is allocated in this pass.

## Smells

0.

## Nitpicks

0.

## Concrete contract aspects found sound

Q2286's earlier missing physical parent is now selected at actual T:34482 before the CapturedWordRaw staging envelope is dropped at T:34569. P:23 keeps semantic namespace pairs separate from the actual physical frame. Public standalone CT_OMath/CT_OMathPara roots start from their genuine closed outer boundary, while legacy private missing context stays Unknown. No preexisting per-Math Ruby receipt is invented. Constructor co-owned views and the use-dependent comparison are substantive operands, with local/default/reset/MC/xsi distinctions and no unused-binding equality requirement at P:59-65. The existing extraction rule owner at T:2129 distinguishes MC bare QName-list tokens from unprefixed xsi:type default dependencies.

The actual Core capture preserves the Start/Empty payload and child event order used by P:49-53. The proposal still requires actual cursor/range association and sealing before a returned owner escapes. Arc/OnceLock backing has no XML/source Arc or child view cycle. Missing/unsealed/invalid metadata is distinct from authored empty. Moving an imported expression keeps its original physical metadata, while fresh returned data comes from the actual emitted declarations. This avoids storage-equality refusal when inherited bindings become local declarations.

Q2287 now distinguishes current typed values from old raw caches. M:607 stores the old text carrier, while M:2265-2299 emits current text and current edge-space policy. P:71 compares current text plus retained independent carrier residue. M:640 selects the current properties owner, so P:73 correctly excludes the parent's dormant full rPr backup as a second property owner. Property masking uses actual qualified identity and property_modeled_attribute at M:2679, retaining unknown attributes and children rather than dropping the carrier. The first accepted m:t premise is supported by valid_expression_shape M:3000, which rejects multiple accepted typed text carriers.

The selection/order amendment is explicit. M:2421-2460 distinguishes source-preserved and generated leading properties. M:2483-2541 builds the actual ranked property/raw emission sequence with stable tie behavior. P:77-81 calls for selected current order against actual fresh input order and a fallibly reserved numeric schedule with actual comparator visits. It names an in-place sort and final insertion-order tie-break, not the old allocating stable sort as a supposedly free metadata operation. No comparison-time XML serialization, whole Math clone or extra read is selected.

The thirteen expression variants at M:280-294 are all in scope. The concrete current graph includes run text/properties, fraction numerator/denominator/type, both script kinds, combined and prescript arguments/alignment, radical degree/base/hide and private degree_present, matrix properties/rows/cells, both limit variants, Nary character/base/sub/sup/growth/location/hide and private subscript_present/superscript_present, delimiter strings/arguments/grow and accent character/base. P:69/P:81 preserves the meaningful selected presence behavior, including source flags which must not simply compare stale history. MathArgument and owner preservation remain part of that graph.

The parent roots are actual existing write/read/identity operations at T:4463 and T:13083 and V:1466/1473. P:29 and P:65 retain their old semantic projection, output offset, copied/generated partition and genuine source/map/fact obligations before final installation. A Math semantic view is not a Source capability. The actual revision caller retains the parsed source Arc and synchronizes genuine same-construction aliases separately. A fresh constructor cannot register current data onto an old source allocation merely because XML agrees.

The new private header/constructor costs are materially disclosed, including real None construction, ordinary clone handle copies, fixed allocation and final RSS/timing debt. P:87 preserves old PartialEq/Eq over old members, so new metadata cannot change is_empty, unsupported-content, writer selection or parser fallback via equality. Inline size_of and shared backing are not double charged. Ordinary None publication still invokes no current/read comparison or numeric schedule. These sound disclosures need the additional decoder-growth decision in Q2290.

## Required verification and handback

TEST-MATRIX.md keeps genuine inherited-to-local, used/unused binding, local/reset/sibling, current text/property edit, replaced property owner, selected order/default/presence, all-variant early/late mismatch, lexical capture, moved expression, metadata loss/old error, all three actual parent roots and None/resource controls. All69 old complete bodies, old Math assertions, external clients and49 baselines stay required. They are unrun obligations, not outcomes of this report. Constructor-local side-output and exact schedules must receive independent applied review before any runtime qualification.

The private existing-file Math access need and the two projection repairs are substantiated. Q2290 prevents treating revision2's entire material allocation contract as clean for implementation. Return to Root for a separate bounded normal revision, different independent contract assessment and explicit adoption. Unaffected existing12-file work can continue under its separate owner.

Only this review file was written. No product, canonical, progress, tracker, compiler, runtime, target, process, formatter, held-tree or stopped-task action occurred. Native source32c1f404 stayed untouched. No applied/source/provider/client/resource/final gate acceptance follows. END.
