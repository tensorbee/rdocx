# F349 Q905 complex-special source, pass 1

**Verdict: 2 defects, 0 smells, 0 nitpicks.** The intended scalar replacement and named persistence regression are concrete. The new writer admission is too broad for retained raw Word elements, and the positional-tab matrix lacks its required attributes. No candidate execution or GREEN is claimed.

## Scope and authentication

Read the author HANDOVER first, canonical Q905 adoption, ended Q900 observation review, complete frozen production/test changes and relevant current special-element admission. This is an independent affected implementation-source review, not a full F349 microscope. Only this review file is written.

Worker packet `.claude/scratch/F-X349-Q905-complex-special-cache-source-20261125` has MANIFEST SHA256 `e5896ee48682cd864a1e68e82c980fe4b0e96a1d085184e32c1ae8e001f64820`. All17 ordinary members authenticate. Before source is `042b96ded1fe315bf3a7e7caf4b070e970a4d33b5fa2cb8d1dce90da2699a057`, fixed source is `4ed8756cc7f563002f9b511100e7eed6ad3fc3dcb453b8afa1e5f1ea29762bb1`, and old production with identical tests is `641fbd68369df6265b73fe6779042e2cba0ebabe03972e11fdcfea5edde6fb65`.

Independently replayed both literal edits and their full inverse. All outside bytes are exact. The strict source-identity function is byte identical, without temporary diagnostics. Both new test bodies are identical in the old/fixed images. All seven actual current source/test/HLD pins authenticate, including unchanged HTML003fe182 and other peers. INPUT.xml is the same692-byte named fixture, SHA256 `4d85b920540066a8f71d1db312977bcc8b919c654f41fdc3505becac4953b8f7`, and occurs exactly in the persistence body. No executable contents were accessed.

## D1, new QName-only deletion also consumes retained raw Word payload

Worker `crates/rdocx-oxml/src/text.rs:27161` through `:27186` and `:27340` through `:27375`, compared with special admission at `:9508` and `:9545`.

All four new alternatives recognize the three Word QNames without qualifying their attributes or payload. A changed cache therefore deletes, for example, `<w:noBreakHyphen x:keep="yes"/>` or a paired Word element containing opaque descendants. The Start branch consumes its whole element with read_to_end. The Empty branch suppresses its whole event. The former source writer preserved these new-name events through its generic branch.

The existing model admission explicitly distinguishes these states. parse_empty_special_character at `:9545` returns None for noBreakHyphen or softHyphen with non-namespace attributes, keeping the element raw. parse_positional_tab at `:9508` similarly returns None for missing/invalid required attributes or extra opaque attributes. Namespace qualification alone does not turn such source into one of the three supported textual values. Q905's adoption at canonical `.claude/plans/F-X349-design.md:331` requires opaque preservation, and the retained F349 contract requires unrelated payload/source to survive scalar replacement at `:112`.

The new positive tests exercise a different namespace for their opaque lookalikes. That rejects foreign-name deletion but does not discriminate a Word-namespaced element whose payload is deliberately unmodelled. The new policy can discard that source while still producing the requested scalar. The strict Field form/instruction/display identity guard is not a substitute for preserving opaque XML.

Restrict the newly added textual replacement to actually supported source payloads, using the existing concrete special admission rules and checked source representation. Preserve the prior raw behavior for opaque attributes, invalid/missing positional-tab attributes and unmodelled payload. A paired representation must qualify its actual contents before it can be consumed as an empty supported special. Keep the existing namespace, direct-run, result/depth, phase, emit-once and checked end-read behavior for admitted values. Do not broaden ordinary tab/break policy or add a new public grammar/API.

Add actual Word-namespace opaque and malformed-special preservation controls alongside valid positives. Their expected retained bytes must not be converted to removal merely because a semantic scalar changes. Keep the identity guard and its exact error unchanged.

## D2, eight positional-tab rows use an unqualified raw fixture

Worker `crates/rdocx-oxml/src/text.rs:31848` through `:31855`, with parser contract at `:9504` through `:9542`.

The matrix constructs every kind with only its element name. Its ptab rows therefore contain `<w:ptab/>` or `<w:ptab></w:ptab>` without alignment, relativeTo or leader. The existing parser documents all three as required and returns None unless each has an actual supported token. These eight prospective rows test an invalid/raw source shape, not the promised supported positional-tab character.

The updater is invoked directly with changed-cache true at `:31885`, and the test then requires disappearance of that QName at `:31898`. With the current candidate this can pass by deleting precisely the raw element that should retain its prior policy under D1. Reparse of only the resulting scalar does not establish the old input had a genuine positional-tab value. The foreign-name control does not repair that missing premise.

Construct valid positional-tab attributes in both XML representations, using the existing accepted alignment, relativeTo and leader tokens. Retain the direct/nested and empty/nonempty dimensions. Assert the relevant actual supported source/value premise before assigning the scalar, with an honest distinction if a paired representation is admitted by checked source grammar rather than the typed projection. Keep missing/invalid-attribute examples as separate preservation negatives instead of counting them as the valid ptab rows. Do not change parser acceptance or weaken the no-stale-character and exact-scalar assertions.

## Other affected assessment

The production diff otherwise retains the old direct/nested depth and outer-result predicates, field phase changes, namespace resolution, emit-once condition and paired-end reader. It adds no ordinary CT_R.content_text change, new special kind, flag, API, module or identity-guard exception. The source-only old/fixed images and exact restoration plan support a same-test comparison after these findings are addressed.

The updater matrix also checks exact foreign source, formatting, other-kind and instruction preservation plus reparsed scalar and emit-once behavior at `crates/rdocx-oxml/src/text.rs:31902`. These are useful semantic discriminators once their positive input domain is corrected. Nested and direct branches remain separate requirements, and one returned test failure will not establish every later row.

The second body uses the real named HTML input and normal parse, actual owner/Complex-child checks, parent cache assignment, pending snapshot serialization, unchanged models, checked reopen and stable reopened bytes. It requires publication success rather than accepting the old refusal. No fixture or expected input was replaced there. Source correspondence is established, but actual baseline RED, fixed GREEN and all120 HTML lifecycle completion remain pending.

## End

Defects: 2. Smells: 0. Nitpicks: 0. These are bounded source and fixture findings, with no candidate compile/body outcome inferred. Preserve all earlier failed epochs and diagnostic limits. Remaining F349 acceptance, full independent microscope, scoped checks, LOCAL349, F396 and final union are unchanged obligations.

No repair, source/plan/shared-state edit, Cargo, parser/test execution, helper/controller, process, target, binary or held/retired access occurred. End of review.
