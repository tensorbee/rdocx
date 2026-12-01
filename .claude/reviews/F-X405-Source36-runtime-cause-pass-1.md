# F-X405 Source36 runtime cause, pass 1

**Reviewed**: actual finite14 execution and three new-control failures against the frozen prefix encoder, original-model acquisition and weighted Word admission graph.
**Verdict**: 2 test-premise defects, 0 smells, 0 nitpicks. No product failure or semantic RED is established by these three panics.

## Authentication and scope

Read the source handover, repository workflow and microscope command, adopted contract and actual raw runtime evidence. Authenticated all34 Source36 packet members against `f09d94dc1d17f0931b9640ebc7e43b29d26c8051148dc1caa25bc547575f0d84`. Authenticated the complete1727387-byte canonical74a6 prefix. The unchanged Source35 afterimage of lower document.rs matches Source36's source-map entry, so its cited collector and guard are the actual Source36 code. Current Root numbering.rs also matches its Source36 source-map hash. Root's different document.rs was not substituted for that frozen image.

Authenticated all127 execution members against `.claude/scratch/F-X405-Source36-lower-layout-native-preparation1-20261201/EXECUTION1/MANIFEST.json`, SHA-256 `9a95396db756b59cb07096952a2be3f96b7df42577688b0add3cfd0a745b4d52`. Read all six raw body stdout/stderr streams and the Root wait receipt. All14 children ended with qualified before/after guards, and all32 configuration guards qualify. The receipt records actual Root56816 outer wait1 and released lane. Both builds and all six catalogues ended0. Three new bodies ended101, while three existing cache bodies ended0 with zero ignored.

The fresh lower artifact is64666840 bytes, SHA-256 `e9d2f714f780537675279afaf8282a26cc38e644f7129c76aa55f5a2f1df99c2`, features empty. The fresh layout artifact is72416528 bytes, SHA-256 `d9275ca3dbf620c87605b02d194131aa71ef03123fa5f7666b6e284f7c8e301f`, features default/system-fonts. Both recorded profiles are debug test profiles. No new compiler, runtime, target or process inspection was performed by this review.

## Defects

### D1, the tests treat the stored namespace context as only the bare Word alias

`.claude/scratch/F-X405-Source36-lower-hdrftr-layout-20261201/after/crates/rdocx-oxml/src/header_footer.rs:1417`

BODY01 fails its first model assertion because the actual word_prefixes vector contains encoded namespace bindings as well as the bare Word alias. Its recorded actual values are the packed w binding, bare w, packed x binding and packed wp binding. The assertion expects only w. No ordinary or contextual whole writer is reached in this body.

This representation is deliberate. `crates/rdocx-oxml/src/numbering.rs:630` encodes a binding as NUL, prefix, NUL and URI. The actual word_prefixes_at loop at675 removes an overridden binding, appends that encoded binding, and appends a separate bare prefix only when the URI is WordprocessingML. Header/footer parsing stores that complete result at frozen header_footer.rs336. No normalization to only Word aliases occurs there.

The same false model appears in the layout negative's claimed exact forest at `.claude/scratch/F-X405-Source36-lower-hdrftr-layout-20261201/after/crates/rdocx-layout/src/engine.rs:19112`. It counts only xmlns:x, its URI and bare w. The actual held collector at frozen header_footer.rs224 also passes EVERY stored word_prefixes string to context_strings. The unchanged Source35 document.rs6185 counts each string's complete byte length, and6478 applies unchanged K124. The seven-operand for_layout at6600 selects that actual part along with the scalar-only main model. The scalar make_input_with_text at frozen engine.rs22624 introduces no other raw or namespace storage in this fixture.

For the exact layout literal, the retained namespace pair contributes7+16=23 bytes. The three stored prefix entries contribute63 bytes for the encoded w binding,1 byte for bare w, and19 bytes for the encoded x binding. Total original held input is106 bytes. Existing K124 therefore gives13144, not2976. Each real xmlns:x attribute attempt costs27. The current loop makes110 successful attempts and spends2970, leaving ample work for the nested writer. Remaining clear state at actual engine.rs19157 is therefore not evidence that the product dropped its parent.

Required correction is the test's source-backed representation and equation, not production or quota policy. Preserve all packed entries. In the lower test, assert the actual binding representation or its exact existing decoded view and retain the current later sum over every stored string. That later lower sum already includes the complete prefix vector and need not be retuned. In the layout test, derive all five terms from the fixed original literal and actual encoder, including both NUL separators. No new getter or public visibility is necessary merely to inspect lower-private storage from the layout crate.

For this exact original layout input the resulting legal depletion is486 successful27-byte attribute productions, leaving22 while the parent is still clear. The subsequent actual27-byte nested declaration must then refuse. This is an input/producer equation derived from current code and unchanged literals, not a measured budget used as a replacement oracle. Do not erase packed context, add padding, read a learned limit to tune the fixture or count generated output as input.

### D2, ordinary instruction nesting does not consume the claimed weighted Word depth

`.claude/scratch/F-X405-Source36-lower-hdrftr-layout-20261201/after/crates/rdocx-oxml/src/header_footer.rs:1551`

BODY02 expects admit_word_model to reject the paragraph holding300 nested FieldArgument::Nested nodes. The actual guard returns Ok, so unwrap_err panics before any header/footer writer invocation.

This is not missing graph traversal. Frozen text.rs8240 traverses nested arguments from both current and original instructions through resource_owner_children. However, frozen document.rs1612 assigns a Field a local weighted cost only when has_ordered_result_owner is true. Frozen text.rs7907 requires an actual ordered_result AND simple source form. Field::new at6880 creates Simple form with ordered_result=None. The entire authored chain therefore adds zero weighted cost, even though its field nodes are visited. Its300 instructions are not300 content-control levels or typed text-box levels. Rejecting them here would change production policy rather than repair the test.

Use a small genuinely weighted old-model fixture and retain the exact priority claim. Existing frozen document.rs27569 to27616 contains a concrete available construction: nested typed text-box anchors with actual shape.text paragraphs or shape.text_body. WordOwner::Anchor local_depth at1613 charges16 for each such anchor, and resource_children reaches its real paragraphs/body. The existing construction checks16 anchors accepted and17 anchors refused, with accepted maxima256. Copying that supported construction into the existing test body requires no new API, module or allowance. Put its resulting drawing run in the Header/Footer paragraph as the current test puts its Field run there.

A precise prospective replacement should retain a16-anchor admission-positive partner and use17 for the named old Word error. The existing word_owner_cost at frozen document.rs1533 yields the actual weighted-limit256 cause. Keep ordinary header/footer and inherited header/footer comparisons against that same old cause, plus the already genuine refused zero-input parent, unchanged pending bytes and healthy scalar independent part. Do not weaken the oracle to arbitrary Err, raise/lower the guard limit, change Word traversal, or use a large scalar payload as a fake depth.

These are source-backed recommendations for a separate normal contract and test remediation phase. No revised fixture was executed by this review.

## Smells

None.

## Nitpicks

None.

## Actual credit and unvisited tails

BODY01 stopped at its first prefix-vector assertion. Its later namespace/raw/record facts, ordinary output, escaping and order, contextual parity, cumulative output count, paid-prefix refusal, fresh independent output and finalization remain unvisited.

BODY02 completed acquisition of the genuine scalar zero-input parent, its actual failed declaration and unchanged pending bytes. It then stopped when the supposed old Word-error model was admitted. None of the four whole-writer priority comparisons, the later healthy scalar output or its inherited refusal partner ran.

BODY03 completed the Header iteration's valid original input, healthy cold/warm layout comparison, nonempty cache assertion and first owner's finish. It acquired the next original-layout parent, made the110 real successful attribute outputs, confirmed that parent still clear and invoked the actual nested variant. It then stopped on the expected-refusal assertion. The local result's later branch, cache-count checks, source-snapshot preservation, full-layout failure, empty caches/media, final finish and independent-part partner remain unvisited. The Footer iteration never ran. Do not describe the unobserved local result as an actual Ok or Err from its source alone.

BODY04 safe_header_footer_variants_reuse_exactly, BODY05 header_footer_media_geometry_and_context_changes_miss and BODY06 header_footer_cache_publishes_transactionally_and_stays_bounded are complete actual passes on Source36. Their narrow current-source variant, geometry/context/media and transactional/bounds credit remains separate from the failed new controls. Reuse it only with the complete functions and actual product dependency closure unchanged. The BODY06 stderr oversized-cache diagnostic accompanies its successful complete test and is not a failure.

The three new controls still require corrected actual runtime qualification. The historical clean applied review is static evidence and is not rewritten as runtime success. Native Q1827, other F405 continuations, full LOCAL/provider/INPUT, HLD/API/SemVer and final gates remain pending. No baseline, profile, input class, Source permission or production behavior change is recommended here.

Review END. Only this report was written. No source, progress, plan, runtime, compiler, controller or target was changed. Return control to Root for registration and separate normal remediation.
