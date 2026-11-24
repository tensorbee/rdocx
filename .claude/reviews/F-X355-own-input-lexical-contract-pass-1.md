# F355 own-input lexical contract, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Focus and independence

Reviewed only Q599's input-only declaration validator at .claude/plans/F-X355-design.md:1403 through1411 and matching progress/governing note after Root's normal proposal phase ended. I authored neither this proposal nor the source author's mechanical partials. The earlier all-row context assessment remains separate. Only this report was written. No source/live edit, Cargo, binary, target, helper/controller/process, held-tree or remote activity occurred.

The plan/progress section is byte identical,2617B, SHA75fa37111b336fc9ad4ab359c8f757201a48d89bf2cabb193dde2809896bfc50. Q599-GOVERNING-NOTE.txt is exactly that section plus its two leading separator newlines. Direct hash of the expressly selected existing core xml.rs matches frozen5e71a6d5b2e2e4e9c3ee833c2c775a64120c16a6188bf94065b70d7c419d85d5.

## Existing callable and complete input shape

Actual crates/oxml-core/src/lib.rs:10 exports xml, and xml.rs:55 publicly exposes validate_strict_xml_1_0 returning Result<(),XmlLexicalError>. Its QName/NCName and reserved-binding helpers remain private. The proposed caller can therefore reuse existing policy without changing core visibility, adding an API or copying a Unicode grammar. This is a real callable, not an assumed predicate.

The shape check at plan1407 is essential and sufficient as a separate obligation: first establish exactly one neutral Empty element, its one complete requested declaration key once, and no extra attribute/content. Existing quick-xml attribute handling must reject malformed/incomplete attribute views rather than accepting a shortened prefix. Only then does the public strict validator assess the actual encoded declaration. This prevents a caller prefix containing attribute syntax from being validated as a different attribute list. It does not parse the actual OOXML owner or admit a source buffer.

The public validator checks UTF-8/literal XML characters, enters lexical namespaces, validates names and decodes/normalizes attribute values. Its private QName logic at core xml.rs:336 rejects invalid or multiply split names, and NCName predicates at:370 onward cover Unicode ranges rather than an ASCII-only subset. Reserved namespace policy at:297 distinguishes default, xml, xmlns and ordinary named bindings. The proposal preserves that existing policy, including named empty-URI refusal and default undeclaration behavior, rather than adding a prefix cap or unrelated URI grammar.

## Schedule, decoding and error custody

Actual retained X FieldXmlStart::push at:5665 checks escaped size/reservation and appends data, but does not supply QName/reserved-binding validation. Q599 correctly does not treat it as that validator. Existing namespace versus ordinary-attribute escaping is also distinct at X:5221 through5243. Implementation must retain the selected actual URI decoding/normalization for current-own equality/conflict checks, rather than compare encoded attribute bytes or assume the generic attribute selector is the namespace selector.

Each requested pair is checked in input order after old root records/paraId and before qualification/children. Existing current-own equal/conflicting and duplicate-input policies remain in force. A reached lexical failure maps to the new own-input InvalidValue path with diagnostic detail. It is not deferred target/visit Pending and cannot be replaced by eventual emitted-Source admission. If optional delivery never reaches that input because of an earlier target/metadata frontier, no invented validation outcome is claimed. See plan1409 and the prior Q378 schedule.

Diagnostic/fixed both perform the real input validation and use the same visit/caller pipeline. Only installation differs. Thus malformed inputs have genuine shared validation, while a valid diagnostic may still fail a later independently authored missing-declaration assertion. Old None calls retain their old behavior. No owner parser, constructor, Source credit or origin authority is supplied by the temporary fragment.

## Bounds and remaining implementation proof

The contract requires checked QName, escaped URI, constant syntax and representable allocation sizes before temporary materialization. It counts the shape scan, strict lexical scan, scope tables, buffers and actual byte work. Existing validator internals do not create a new universal fallible-allocation guarantee or free work. Actual incompatible funding/admission must stop for disposition rather than receive a new quota. No allocation-fault or runtime result is established here.

No additional validator policy decision blocking this selected bounded direction was identified. Exact encoding/shape checks, checked allocation implementation, diagnostic/fixed identity and genuine tests still need separate source and runtime assessment. Valid Unicode, malformed complete keys, reserved bindings, escaping/decoded equality, input order and reached error frontiers must remain discriminating. This focused pass grants neither the larger source lease nor provider/full B1-B2/formal/final acceptance. Review phase ends here without remediation.
