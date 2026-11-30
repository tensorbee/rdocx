# F-X374 Q1605/Q1606 applied source pass 1

Verdict: 0 defects, 0 smells, 0 nitpicks. Review END.

Independent narrow test-only assessment. I authored neither correction. Native2 actual28/2 evidence is assessed separately in resource-native-execution-pass-2. This source assessment does not turn either historical failure into GREEN.

Authenticated all23 members of `.claude/scratch/F-X374-Q1605-Q1606-source1-20261130/MANIFEST.json`, SHA-256 `bfb33c00e0041e00d7efe68b193982019ca66d1f31e3bd3e7aa5e6222b5395ae`, and HANDOVERa08bb687. Both applied afterimages equal the worker files. Independently reconstructed complete forward/inverse diffs. Both full prefixes before the actual tests module are byte-exact0519. Live7333/source355/config30/Native24 match successor maps, source355 `02adb78873e88e7bdbd1673d790d40b6b24b58939d6f220f5f9181ccfd5efdbf`. All30 selector names/order remain. No shipping production, allowance, Source, parser policy or public API changes are present.

## Q1606 namespace assertion

Immutable AFTER/document.rs:38867 adds an independent namespace-value decoder using the actual resolved Namespace bytes, a library Attribute and the reader's Decoder. Directive namespace matching at38893, grant URI resolution at38907, foreign element at38916 and foreign attribute at38928 all compare decoded XML namespace meanings. Qualified local names, actual inherited grant membership, required id991 and final found-positive assertion remain.

Locked quick-xml0.41.0 primary source `src/name.rs:339` explicitly states Namespace bytes are non-normalized declaration attribute values. Its `src/events/attributes.rs:205` accepts XmlVersion and Decoder and returns decoded/normalized Cow string using predefined entities. The correction consumes that result into an owned String before the local namespace reference expires. It neither reads product metadata nor uses the product RAW-closure helper as its oracle. It normalizes URI values, not QName local names or identity by text.

AFTER/text.rs:57077 adds two fixed `&amp;` and `&#38;` declaration spellings for one exact decoded URI, with qualified element, attribute, grant and id991. Independently verified the entire original R9 function becomes byte-exact after removing only this additive pair. Its three destination scopes and original escaped case retain all original literals and assertions. This is a standards/API-backed oracle correction, not learning a passing URI or graph from output. It does not assert which original R9 invocation failed in native2.

## Q1605 real standalone context

The original R16 output already passed its independent resolved foreign-grant assertion before the native2 standalone-reader failure. Existing Publication bindings provide canonical Word ancestry in BEFORE/text.rs:1045, and generated_word_start_in1326 uses that policy. The standalone paragraph reader at23010 instead requires a physical Word binding. Existing test precedent at52097 closes the binding before standalone parsing. Thus an unbound fragment is not independently a standalone document.

AFTER/text.rs:57620 wraps the exact output bytes in a genuine canonical Word document/body and parses through CT_Document. It does not edit the emitted paragraph or grant payload. The original input, clone/shift/filter operations, exact private record checks, raw child ordinal, metadata-not-emitted assertion and foreign-grant check remain. The final text expectation remains exactly beforeafter. The correction supplies the declared outer namespace frame rather than relaxing a reader, accepting arbitrary Err or repairing output before inspecting its foreign context.

## Boundaries

No unsupported fixture or oracle reduction was found. Both corrections remain uncompiled and unrun. The original native2 source0519, complete28/2 result and failed reopen/reference observations remain immutable. A later separately granted source02ad qualification is required. Upper public cards, same-input Python, old sweeps, sensitivities, HLD and full working/scoped/final obligations are unchanged. This pass ran no product code, helper, compiler, formatter or import, and changed only this review report.
