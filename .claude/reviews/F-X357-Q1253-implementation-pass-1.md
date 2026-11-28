# F357 Q1253 implementation component pass 1

Defects: 2, Q1258 compiler callsite and Q1259 strict trivia. Smells: 0. Nitpicks: 0. The component is not qualified by Native23.

Authenticated all fifteen immutable Source2 members against manifest `f4160e43f328e45d85c937dd0c09ed8591fa3255cc3376d7633607ad6fe6ce1d`. Styles SHA is `306ea504ef4b3c4aa2cc965dce08f12db9c72fb0fee9711e75cbe64048c7a764`, table SHA `f3256d4f6c484d6332a9d3c9b29e4c3105551adb2260ecbf79c2aa1957e5ee05`. Reviewed all changed production and test hunks against the adopted Q1253 contract, prior contract review and actual OLD baseline. Source citations refer to the packet's full after-images, not later author edits. Only this report was written.

## D1, Q1258: existing observed Style test omits the new operand

The actual existing test call at `crates/rdocx-oxml/src/styles.rs:9831` still passes two arguments to the now-three-argument write_xml_with_styles. Authenticated Native23 runtime manifest `bc276df434af56b477b6b007a6dffd9e82db5a0a447055b0c66bef1b08278500` contains thirteen members. Its sole actual LIB exits101 with E0061 at that call (`F-X357-Q1253-cached-producer-native23-results-20261128/LIB.stdout:31`). Its direct receipt and all229 initial/PRE/POST/final guards match. There is no new test artifact. All four catalogues and four bodies are explicitly unvisited.

Pass the intended missing publication-header None at this existing caller. Do not supply a synthetic header or change its old scalar assertions. This is mechanical test plumbing, not product semantic RED or a reason to reopen the approved mechanism.

## D2, Q1259: new strict completion admits non-XML form feed as trivia

Both new leading and trailing Text guards use u8::is_ascii_whitespace (`styles.rs:7333`, `styles.rs:7356`). This includes byte0x0C FORM FEED. XML S is only space, TAB, CR and LF. Therefore an otherwise complete, default-compatible Word tblPr cache with literal form feed before or after its root can pass these new gates as permitted trivia, contrary to the strict nontrivia/malformed refusal contract. This is a source-supported eligibility defect, not an observed Native23 semantic result.

The pinned parser does not reject that byte before these guards. Cargo.lock pins quick-xml0.41.0. Its buffered Reader read_text searches only '<' and '&', copies all intervening bytes and returns UpToMarkup or UpToEof (`/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0/src/reader/buffered_reader.rs:72`, `buffered_reader.rs:108`). The shared reader emits nonempty Text at EOF (`quick-xml-0.41.0/src/reader/mod.rs:354`), and emit_text wraps the bytes without XML-character validation (`quick-xml-0.41.0/src/reader/state.rs:63`). Pinned Rust1.97.1 explicitly implements is_ascii_whitespace with form feed included (`/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/lib/rustlib/src/rust/library/core/src/num/mod.rs:1157`). Vertical tab is excluded by that implementation and is not the demonstrated hole.

Use exact XML S in both new strict-only guards. Require literal leading and trailing form-feed negatives alongside real XML-S positives, preserving old raw bytes and None-mode behavior. No global parser change, extra reader, normalization, Source waiver or expanded eligibility is needed. The existing strict context matrix does not cover this byte, and has not run in Native23.

## Remaining component trace

The actual old cached raw write executes first at styles.rs:4367. Only after its success and genuine Some observation/publication/style headers does the helper run. Full publication and Style borrow their actual already-built headers, while ordinary None consumes its old header. The private optional argument's actual production callers and old parser None forwarding are concrete. Missing context and changed typed branches do not call the new cached producer. No header clone, ambient getter or persistent namespace cache was introduced.

Strict mode uses the same actual Reader and constructor. Root-local namespace declarations are applied before strict Word/QName qualification. The optional table matching-end sink distinguishes EOF and mismatched qualified endings. Start and Empty roots consume that Reader through the tail. Ordinary completion None retains the old permissive parser behavior. Outside the strict-trivia defect, the proposed first-root/end/second-root/declaration/tail boundaries are represented in the implementation.

The actual parsed table is compared through the existing seventeen-field semantic projection, and explicitly dropped before the next style child (`styles.rs:7402`, `styles.rs:7404`). change/revision_xml/extra_xml remain unowned and literal-copy authoritative. Actual reader assignments share the existing selected StyleProperty22/Table owner and generation. Qualified ranges are bounded/rebased by existing copy machinery and committed only against the already-successful exact copy. Refused attempts clear their attempted subtree and preserve conservative unit veto, with no unrelated authority reset. No output reparse or cache equality alone supplies eligibility.

ReaderIo preserves only ErrorKind in the existing private pending channel (`styles.rs:303`, `styles.rs:7413`). The cached helper returns no error through the conservative writer Result. Existing first pending metadata failure wins and all later writes continue. In the unchanged Native caller, full_publication_plan outer Result still supplies serializability classification, while pending observation error remains inside the plan. Actual mandatory output/root/read/proof/classifier stages precede omissions? (`crates/rdocx/src/document.rs:34286`, `document.rs:34315`). Thus this new parser failure is not cached as Native Unserializable merely because it is an observation failure. No new Native source changes are present.

The bounded-writer tests meaningfully distinguish complete copy, missing header, changed typed, actual partial raw-write failure and later-write failure. The ReaderIo priority case explicitly seeds the private pending channel and does not pretend an in-memory reader performed IO. Test-only counters separately observe actual cached-parser entry and returned temporary-model lifetime. They do not measure every nested allocation or all parser work. The real parser/context/model allocations and extended header lifetimes remain new work, not free Source or a new quota.

The eleven context cases cover both empty root forms, permitted trivia, local/inherited alias, shadows, tail payload, declaration, DOCTYPE and wrong ending, but the form-feed omission above remains. The original positive six-case and untrusted eight-case tests are byte-identical to OLD. All four bodies are still unvisited after the compiler failure, so none earns fixed-source success yet.

Q1249 helper/reader/staging functions and its four existing controls remain unchanged. Their actual selected/main/default fixtures do not enter the new table cache branch, and defaults use their separate unchanged writer. Their earlier source-bound successes remain applicable to those unaffected decisions, with header lifetime overhead disclosed, not promoted to a new artifact or full component pass.

A corrected compile, affected complete bodies and the two supported findings must qualify before this component is clean. All165/23, B1, Native integration, meaningful faults, full feature microscope, scoped and final gates remain pending. No source repair or runtime operation occurred during this review.

END. Review-only lease released.
