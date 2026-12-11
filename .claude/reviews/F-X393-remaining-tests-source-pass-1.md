# F-X393 remaining tests source pass 1

Bounded source assessment of three unapplied-to-runtime template tests. No execution, source changes or complete microscope performed.

Verdict: 1 test-source defect, 0 structural smells, 0 nitpicks.

Authenticated all12 ordinary packet members and manifest SHA256 `34ee966df9f1b0e806ee175ae500373676b4d9e90064c39163e1faaabe3fed0f`. The insertion at its recorded offset produces fixed template `c249a24500a3fc41a7cb3bfd440269ed1eee158f3beda5436209c733c693aaf7`, and removing it recovers d34e31c4 exactly. Both complete unified diffs are exact. The old nine bodies and 233450-byte product/observer prefix890c2995 remain unchanged.

## D1, glossary raw child supplies String to a byte-vector field

Worker `.claude/scratch/F-X393-remaining-template-source/fixed-template.rs:7283`. Field declaration: canonical `crates/rdocx-oxml/src/text.rs:17327`.

CT_P.extra_xml requires `(usize, Vec<u8>)`, but the new opaque glossary child uses a string literal followed by to_owned, producing String. The intended test cannot compile with that tuple. Convert this exact test-input literal to owned bytes, for example as_bytes().to_vec(), without changing its content, insertion position or any assertion. This is an explicit owned fixture payload, not a production carrier or Source-origin shortcut. No compile result is inferred by source review.

## Other bounded assessment

The overlap case at fixed-template.rs:6994 obtains real table/cell programs, actual same-operation source inventory, parse and evaluation before deliberately duplicating one returned child in negative metadata. It does not call that duplicate a new healthy Source. The required exact overlap error and unchanged candidate package/model can qualify the C05 boundary only if execution reaches that boundary. An earlier child/source/setup error remains an unqualified attempt. No expected overlap result is awarded here.

The related-owner case at :7102 uses public header/footer/endnote/comment creation and a complete saved/reopened input. It captures actual original full ContentLocation values through public source inventory, then requires complete location equality, exact path membership and occurrences across the formatter route. It also requires all three route outputs, escaped owner values, actual endnote/reference IDs, literal comment bytes/no callback and unrelated custom bytes through reopen. This is a meaningful extension beyond Debug-location distinctness. It preserves the existing comment exclusion rather than introducing comment rendering.

The glossary case at :7269 uses the real public building-block producer, returned glossary part and entry ordinal. It requires an actual body scalar/callback while the glossary's template-looking text and opaque payload remain literal, with exact complete glossary bytes and entry metadata after reopen. The current related-source enumeration at canonical document.rs:33923 and scoped template loop at :53713 do not admit glossary roots. Model preparation lineage is not admission. Thus the test correctly treats glossary as preservation/no formatter, correcting any broader inference from lineage alone.

No product helper, public API, new hook, fabricated Source/role or allowance is added. These tests do not qualify all actual real-copy/parser/package or failing producer boundaries, final Document reopen, three F331 integration controls, HLD, restored meaningful mutants, scoped verification or full independent microscope. All three are UNRUN and D1 must be corrected before compilation can establish their membership and stages. Full LOCAL/provider and final acceptance remain pending. End of bounded review.
