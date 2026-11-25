# F-X395 language representation contract, pass 1

Verdict: 0 defects, 0 smells and 0 nitpicks in the bounded Q1003/Q1004 language amendment. This closes this representation and Source-escaping contract only. The proposed source and tests remain unapplied, uncompiled and unrun. NumPr and broader source1 findings remain separate.

## Handover and identities

Read HANDOVER first and authenticated all17 ordinary members of active395 `F-X395-Q1003-Q1004-language-proposal1-20261125`, manifest `05c258de71c4a803751ef0904af8bee048fccd16ce0c2b4ed72ca0c5b38469a8`. PROPOSAL.md is `62101172ac4d63e79923b3091d420e98a60e9b4c4daedc8cf4c5d90b04795fba`. Production candidate is `f21829c2ff40c266e757f8f3acd8b6a234ecfa3a423237e78c9c9b1284e81b30`.

Reproduced the complete production diff and inverse between current RPr `6bd9fde5713a0494662a49152799e9faa5f22abb3e659bc7a27d1ebc54a4210a` and candidate. Independently matched the immutable donor to the canonical707 Git object, donor RPr `76a719e21b7e6433d0031b21e76288aec2dae054bdb275441b497f646748ed58`. The two new formatted test bodies are identical in current-with-tests and candidate-with-tests. The Source discriminator is identical across donor, current and candidate test images. No retired worktree or executable was accessed.

## Existing decoded bag and finite ingress adapter

Donor parse_language_attributes at donor-run_properties.rs:2592-2612 decodes and normalizes every value before selecting modeled language fields or retaining unknown pairs. Current parse_language_attributes preserves that convention. Clone and merge also preserve the existing vector. Therefore language extras cannot safely receive the shared utility's lexical namespace additions without an adapter. This is distinct from the other lexical property bags.

Candidate lexical_language_attributes at candidate-run_properties.rs:2804-2820 encodes semantic pairs into a temporary BytesStart through the actual push_attribute_value, then extracts their lexical names and values. It neither unescapes old strings nor changes model storage. Its two consumers are the real ingress closure and scoped emission guard, rather than a second language model.

Candidate close_language_attribute_scope at:2824-2862 records the original length, closes only the temporary lexical vector and stages additions separately. The shared close_property_attribute_scope at frozen properties.rs:88-167 appends only needed declarations and preserves existing entries. Each appended name is resolved against the actual read bindings overlaid by raw_namespace_declarations of the actual input start. The adapter appends that decoded URI to the real bag only after preparing every addition. It does not take namespace data from the generated destination or decode an arbitrary old value. Original names, semantic strings and order remain intact, and only necessary declarations are appended in the utility's existing order.

The two selected language reader calls remain after successful decoding. The Start branch keeps its existing explicit-empty eligibility restriction. No other attributed paired grammar or property bag changes.

## Both role consumers and exact encoding

The donor Source writer feeds decoded extras to push_raw at donor-run_properties.rs:2148-2151, while Publication uses push at:2167-2169. The new Source/scoped loop at candidate-run_properties.rs:2337-2340 uses push before qualification. Existing context, role, qualifier selection and attribute order remain. Legacy Publication's post-modeled push loop and the empty-extras fast path are unchanged.

This Source behavior correction is explicitly adopted by Q1004 at canonical03e554b7. Entity-bearing semantic values previously inserted as lexical bytes can change or invalidate output. Escaping them once intentionally changes those outputs to the same-meaning XML representation. The amendment must retain its HLD10 and final compatibility accounting. It is not an unchanged-Source claim or a broader role-policy amendment.

FieldXmlStart::push at text.rs:5914-5932 calls the same push_attribute_value used by the temporary lexical adapter. Thus the guard at candidate-run_properties.rs:2361-2369 receives the exact emitted spelling, rather than comparing decoded strings with raw attribute bytes. A literal amp entity sequence remaining after one input decode is escaped once as data, without a second unescape or double encoding of stored values.

Whitespace does not require a separately invented encoder rule. push_attribute_value at text.rs:5492-5500 selects attribute escaping for ordinary attributes and the established text selector for namespace declarations. The existing meaningful attribute_values_write_whitespace_as_decimal_references test at text.rs:47956-47994 exercises the actual helper with tab, LF, CR and CRLF references and checks the separate namespace-declaration selector. The new adapter calls this exact helper, and actual push does too. The proposed language bodies use entities and quotes, so no new language-whitespace runtime coverage is credited. Encoder identity and the existing discriminator are sufficient for this bounded change, without asserting any fresh execution.

## Proposed tests and limits

The closure body has four finite local/inherited and Empty/explicit-empty-paired inputs. It qualifies actual decoded bag entries before writing, then checks real emitted values and actual x/z bindings in both roles while preserving the model. Scoped Publication uses the normal paragraph writer. Source uses the literal actual receiver-root bindings, without a Source factory or invented historical authority.

The identical Source discriminator on all three epochs begins with a normally parsed checked run and actual decoded supplied namespace/value entries. The actual writer Result or subsequent XML/attribute assertion may be the first donor failure. That frontier must be recorded honestly. A writer refusal after the valid model premises is not a successful output scan. Build or input-admission failure cannot qualify as semantic RED. The same body retains Publication as its control, exact original receiver opening, decoded value/count assertions and noMutation checks.

Future execution must establish the actual donor Source RED and fixed result, then the current/fixed closure outcomes on their exact source epochs. No result follows from the static checks here. Q1005 numPr, Q1006 consolidation, all frozen source1 concerns, mutants, scoped verification, full microscope and final integrated gates remain pending. This review grants no compile, implementation or completion action and wrote only its canonical report.

Defects: 0. Smells: 0. Nitpicks: 0. End of this bounded language contract pass.
