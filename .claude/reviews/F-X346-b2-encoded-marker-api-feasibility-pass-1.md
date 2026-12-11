# F346 encoded-marker API feasibility pass 1

## Scope and evidence

Independent bounded factual assessment of the sealed normal 10-member feasibility packet. This reviewer did not author that packet. Previously authored qualified-capture and previously reviewed Begin-only contracts are adopted documentary boundaries, not newly reassessed implementation authority.

Read complete HND, RESULTS, read account, primary-source inventory, API comparison, decision/protection, fetch limits, selected-type excerpt, author authentication and direct pins. Authenticated normal manifest SHA `216ea8277697144ce6da1fb78e4fb8eeeed66bfd446432a7dd842368366e1a95`, all 10 members and all 8 direct pins before and after review. Also authenticated and read the three-member official normalizer input, manifest SHA `dc192e481dc2e634f096c9782dfb3a2957de486fbe39135a50c34b1fad9a218c`, before and after review. No predecessor graph was expanded.

Verified exact quick-xml 0.41.0 official generated documentation and W3C XML 1.0 Fifth Edition reference grammar on 23 November 2026. Direct web opens initially returned Internal Error/cache failures for several pages. A read-only HTTPS attempt for Attribute, Decoder and BytesRef failed sandbox DNS and obtained no response body. Later official-link traversal through the crate and module indexes recovered those three pages and unescape. No escalated retry was needed. The normalizer declaration/allocation paragraph remains verified through Root's authenticated minimal official receipt, not an independently retrieved raw HTML body here.

Generated documentation responses included incidental crate descriptions, standard trait sections and unrelated API entries. They supply no conclusion. No Source link, implementation body, installed helper, product tree, target, artifact, executable, compiler or runtime was accessed. Only this review report was written.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

## Factual assessment

The Attribute families return Cow values, omit a caller output operand and document allocations for the relevant escaped/normalized inputs. The report correctly rejects treating Cow or a separately reserved String as a complete fallible-output guarantee (`RESULTS.md:5`). [Official Attribute API](https://docs.rs/quick-xml/0.41.0/quick_xml/events/attributes/struct.Attribute.html).

The whole-value escape APIs likewise provide a return value rather than caller-managed output. In particular the custom resolver does not intercept numeric references, so it is not a complete per-reference accounting hook. This supports the bounded distinction in `RESULTS.md:7`, without establishing exhaustive absence of all possible compositions. [Unescape API](https://docs.rs/quick-xml/0.41.0/quick_xml/escape/fn.unescape.html), [custom resolver API](https://docs.rs/quick-xml/0.41.0/quick_xml/escape/fn.unescape_with.html).

Decoder::decode_into exposes a String destination for charset decoding. Its documentation supplies neither XML reference expansion nor the required no-growth/refusal policy (`RESULTS.md:9`). The latter is an inference about the inspected contract's sufficiency, not an inspected implementation fact. [Official Decoder API](https://docs.rs/quick-xml/0.41.0/quick_xml/encoding/struct.Decoder.html#method.decode_into).

BytesRef offers borrowing construction and scalar reference resolution, with an explicit legal-character validation limitation. The named XML resolver returns static replacement text. Neither public surface alone establishes whole-value tokenization, all-path allocation behavior or quantitative work bounds. The report keeps them as possible primitives only (`RESULTS.md:11`). [BytesRef API](https://docs.rs/quick-xml/0.41.0/quick_xml/events/struct.BytesRef.html#method.resolve_char_ref), [XML resolver API](https://docs.rs/quick-xml/0.41.0/quick_xml/escape/fn.resolve_xml_entity.html).

The retained normalizer declaration has five operands, a Cow result and a mutable operation-owned String callback, with no fallible output-allocation callback. Its retained allocation paragraph supports the report's limited conclusion (`RESULTS.md:15`). [Official normalizer API](https://docs.rs/quick-xml/0.41.0/quick_xml/escape/fn.normalize_attribute_value.html).

XML character-reference grammar admits one or more decimal or hexadecimal digits. It supplies no fixed digit-count limit, including for leading zeroes. The report correctly leaves grammar/refusal and actual product feature parity to a separate contract (`RESULTS.md:13`, `RESULTS.md:21`). [W3C XML 1.0 section 4.1](https://www.w3.org/TR/2008/REC-xml-20081126/#sec-references).

The recommendation selects only a next design question. It does not authorize a scanner, decoder, helper or source implementation. Begin-only semantic receipt plus literal Separate/End remains the adopted bounded path. Any future alternative still needs real Q669 precharges and fallible growth, unchanged semantic error priority, complete-value/refusal policy and genuine same-source/birth/constructor/register/push/survivor proof. Encoded, named/intrinsic, rebinding and other unresolved domains remain acceptance blockers. No exhaustive absence, runtime, measured funding or full B2 claim is introduced (`RESULTS.md:3`, `RESULTS.md:19`, `RESULTS.md:21`, `RESULTS.md:23`, `RESULTS.md:25`).

END.
