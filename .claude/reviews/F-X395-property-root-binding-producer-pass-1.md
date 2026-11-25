# F-X395 property root binding producer, pass 1

Verdict: 1 defect, 0 smells and 0 nitpicks. Both property-root producers share the same actual declaration omission. This bounded source finding does not close the separate Source-frame bridge or approve an implementation.

## Scope and identity

Read the current Q1011/Q1012 checkpoint proposal, existing canonical plan and Q1010 disposition, latest progress and the actual reader, retention and namespace helpers. Worker branch remains work/f-x395-codex with its existing dirty implementation. F395 remains in-progress. I authored no product implementation or proposed carrier change.

Actual lower text is `b663ab6534050ef38b533d65a228bfe3dfbd3a36032cd4dc8c0cd2b6075d602d`, RPr is `1021f2f7333a73947e3da478bd3363a7f102ee7cad9ae8714ea2942a0254edce`, and numbering is `95511dbf0f558b2f547af9492425279a984377bb738fbb4c214c6a8d98f54a50`. Verified all25 live size/digest pairs in checkpoint1 SOURCE25.json, whose SHA-256 is `749ec1f02b886b6cd2e904e27e72a6328ca89e8b3b97443201fd8017c89d19ac`. Citations below refer to that unchanged current source. No runtime was performed.

## D1, genuine property-root declarations are filtered against a different scalar domain

Citations: `crates/rdocx-oxml/src/numbering.rs:650`, `:1457`, `:1460`, `:1526`, `:1527`, `:1556`, `:1575`, `crates/rdocx-oxml/src/run_properties.rs:1520`, and `crates/rdocx-oxml/src/paragraph_properties.rs:1232`.

namespace_bindings deliberately returns only encoded namespace entries. A bare scalar Word alias such as the inherited vector containing only w supplies no pair to that map. local_namespace_overrides uses a different comparison. It treats the same bare alias as an inherited Word binding when deciding whether to return an actual root declaration.

For a physical `<w:rPr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` under inherited bare w, namespace_bindings returns an empty map. local_namespace_overrides suppresses the root's actual xmlns:w because its URI equals the scalar alias's assumed Word URI. The RPr producer then merges two empty maps and passes an owner map lacking the physically declared binding into its child reader. The analogous PPr root takes exactly the same failing construction at1457-1462. These are genuine supplied root declarations, not bindings inferred from conventional spelling or a generated destination.

The lost fact has a concrete retention consumer. A child such as `<w:opaque/>` under either root is captured and passed with owner_bindings to raw_with_external_bindings. That helper at `text.rs:31432` selects only external dependencies actually available in its operand. With the incorrectly empty owner, it cannot close this child's genuine Word w dependency. Its no-bindings branch at `:31439` returns the raw child without that declaration. The original property root is discarded by the typed model. The resulting retained record therefore cannot independently distinguish this physical root binding from an absent binding when composed under a different actual owner. Correct canonical output in one destination would not repair the missing original fact.

The same mismatch reaches structured attribute closure and nested paragraph-mark properties. PPr passes its owner map into parse_scoped_rpr_with_owner_bindings at `paragraph_properties.rs:902`. RPr's own root locals must then overlay that real inherited owner. Fixing only the ordinary CT_R route would leave the paragraph-root and mark route inconsistent. This is a source-proved producer defect, not an executed output or a claim about a currently failed Native fixture.

## Bounded alternative and caller effects

At the two root producers, obtain actual decoded physical declarations through raw_namespace_declarations(start), then merge them into the existing actual encoded/inherited owner maps. RPr still overlays explicit inherited_owner_bindings before its own root declarations. PPr still passes its separate original enclosing consumer map. word_prefixes_at and all scalar-name/toggle decisions remain separate and unchanged. Neither a bare alias alone nor a publication destination becomes an owner namespace fact.

The existing raw_namespace_declarations at `text.rs:31627` and local_namespace_overrides both iterate and validate root attributes and decode namespace values with the actual start decoder. The new local producer need not reparse a child, add a model/public field or select a new role. Existing Empty/EOF defaults, observation initialization and root-reader errors remain their original call boundaries. This does not justify replacing every other local_namespace_overrides caller. Nested numPr and section callers have different retained-owner equations and require their own evidence before any further change.

Using all physical declarations can also move a redundant encoded declaration to the end of the merged owner vector, because merged_owner_bindings removes the old prefix and appends the local pair at `numbering.rs:1603`. Its effective map can be unchanged while generated closure declaration order differs. The exact correction must account for that observable representation/byte effect rather than claim unconditional byte identity. Existing unknown child and attribute bytes, relative order and namespace meaning remain preservation obligations. Record newly retained namespace data and any intentional serialization differences in the approved HLD/compatibility and final SemVer accounting.

## Finite checks and unresolved bridge

The affected checks should independently exercise both root readers with inherited bare w and a physically repeated Word xmlns:w, retaining a real child dependency. Include the same bare input without a physical declaration as an absence control, actual encoded inherited declarations with redundant roots, foreign/empty local shadows and nested PPr/rPr declaration precedence. Inspect actual retained declaration/expanded-name meaning and original model/raw order, rather than scalar decode success alone. Verify the actual Source and Publication consumers on their specified real contexts, meaningful reopen or specified refusal, noMutation and relevant error/observation frontiers. Preserve the existing Ruby late-None and earlier-error controls. No check has run in this review.

The separate Source bridge remains open. A per-rPr operand still needs the exact actual reader equation across ordinary, mark, Ruby, captured/rebound and part-reader routes. Correct root declarations remove this one suppression mismatch but do not prove that qualification's lexical histories equal every actual reader owner map. Borrowed Empty-event retention preflight also needs explicit equivalence to the real constructor's fallible work, without creating an expanded capture in the negative-facts qualifier. No known=false shortcut, reduced admission, new allowance or Source permission is selected here.

Smells: 0. Nitpicks: 0. Only this canonical review was written. No product, test, plan, progress or status changed. No Cargo, runtime, executable, network, process inquiry or cleanup occurred. End of this bounded pass.
