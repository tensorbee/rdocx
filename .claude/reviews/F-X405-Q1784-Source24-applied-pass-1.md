# F405 Q1784 Source24 applied review, pass 1

Result: **0 defects, 0 smells, 0 nitpicks** in the bounded test depletion repair. This does not supply runtime or full provider acceptance.

## Authentication and scope

Read HANDOVER first and authenticated all 22 members of `.claude/scratch/F-X405-Q1784-source24-20261201/MANIFEST.json`, SHA-256 `c6c47f5dbe7486c7004f42098088ad2ffea2ed91bbcc7001f1673d6c647b18e8`. HANDOVER matches `cb2aff77bb8725b7b8c28187820cdcfc156429a7fc431e912ce88a88fa35f6ca`. The current worker matches all 355 source pins and modes, 30 configuration pins and five HLD pins. Progress matches `55985456eb4726df5a135aba84ad02562b66c3ed68f1f9ff777c31f03c30bcd9`. The full inverse image equals the before image, and independently substituting the exact old depletion block for the new block recovers the entire before file.

Only the existing foreign-owner test depletion block changes. Its input literal, actual parent, all earlier checks, the 16384 ceiling and all later sticky/error/no-output/no-acquisition/fresh-None assertions remain exact. All production bytes and other 354 sources remain unchanged. Source23 Native is the retained baseline, not newly assessed or qualified here. The operative plan remains bc3cb528, with worker plan historical.

I diagnosed the earlier Q1784 cause but authored neither this repair nor its Rust. Read the complete delta and relevant actual collector, record, acquisition and producer code. No compiler, test or target operation was run during this review.

## Independent held-slot and demand derivation

The derivation at `.claude/scratch/F-X405-Q1784-source24-20261201/after/crates/rdocx-oxml/src/document.rs:17074` is based on actual model members, not on reading capture_limit and declaring it correct. The test independently encodes and asserts the exact paragraph root record and checks the actual member layout before comparing the resulting expected limit to state.

The collector confirms that sum. Document collection at the same image's line 6263 counts extra_namespaces as key/value context slots, namespace-valued root attributes, background slots and the Body edge. The fixture asserts exactly one extra pair, xmlns:x and urn:fx405:opaque, totaling 7 plus 16 bytes, and empty other document slots. Body collection at line 6189 counts its retained root record and section when present, then children. This Body has neither record nor section and exactly one Paragraph.

Paragraph collection at line 6194 counts every extra_xml record, properties and nested owners. The actual sole record is independently required to be the 128-byte rdocxRootAttributes record containing w:keep, its foreign w declaration and the actual Word alias q. This order follows the unchanged RootAttributePlan attribute/used-prefix emission and foreign alias handback, already traced in Q1782. Remaining contributing paragraph containers are asserted absent. Run collection at line 6204 counts raw/property/Field/drawing storage, not scalar Text content. The fixture asserts a single plain kept text run and empty raw, properties and alternate drawings.

The actual for_document call supplies only the document, with no notes, comments, glossary or shared story buffers. Thus B is independently 7+16+128=151. `acquire_model_capture` at line 6468 uses the checked multiplier W_NS.len()+64=124 and initializes baseline/spent to zero, giving L=18724. Owner/slot de-duplication introduces no additional byte contribution for this simple graph. The expected record is an assertion oracle, not installed as another owner or used to credit generated output.

The first actual push has D=7+16+4=27. The selected API at line 6636 derives that amount from its real declaration arguments, admits it before append and returns true only after the push. The unchanged 16384 ceiling supplies 442368 bytes of positive demand, greater than the independently derived entire limit even without counting the separate initial push. No failure count is learned and no ceiling, literal, capacity or quota is tuned.

## Actual discriminator and preservation

The new phase first requires the actual appended bytes and exact positive spent delta, after checking the earlier Source emissions left zero demand. State inspection checks the independent equation rather than supplying its expected value. Each loop attempt creates a fresh one-declaration BytesStart and invokes the same existing parent, avoiding duplicate attributes or generated input registration.

Success checks exact output and a further 27-byte charge. The first actual refusal must preserve the pending bare element, prior spent value and initial completed output. Ok(false) on these fixed short arguments is rejected, rather than confused with resource refusal. The existing private debit keeps successful charges and sticky state. No refund, fresh owner, numerical setter, fabricated source or producer replay is introduced.

The unchanged foreign paragraph attempt then tests sticky refusal on that same owner before output and without another acquisition. The unchanged final independent None partner remains required. The old zero-demand frame premise is removed explicitly, while the failed actual Source22 receipt remains historical failure. No production frame charge is invented to force the test through.

## Disposition and limits

Defects: **0**. Smells: **0**. Nitpicks: **0**.

Q1784's source-level depletion premise is repaired. No Source24 runtime result was supplied before this report, so the complete test, actual finite refusal and later tails remain unqualified here. Earlier completed assertions retain only their actual historical scope. Source23 Native, remaining directed controls, full F405 ownership/consumer scope, LOCAL, HLD and final gates remain separate. Review ends without edits or execution.
