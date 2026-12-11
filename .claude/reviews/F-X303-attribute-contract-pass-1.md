# F-X303 local numeric attribute contract review, pass 1

Independent reviewer: cell_picture_review. Successor preparation author: s96_parallel_readiness.

Result: 0 defects, 0 smells, 0 nits in the new finite source-contract proposal. This is not approval of the original F303 draft, its other mechanisms or an implementation. This reviewer authored the original batch B draft and gives it no new independent credit here. No parser, import, compiler, product, fixture, test or measurement ran. Only this private review file was written.

## Authenticated scope

Read the complete `/private/tmp/s961-f303-attribute-contract-closure-1` packet, the current F303 draft for scope consistency, the actual two helpers and their numeric callers, shared theme consumers and the locked quick-xml primary source.

- MANIFEST.json: `15675b080851e12bacea86bf09c7ec4147dfde124c7abfa54988509a3db0d08d`. All 5 members match their declared hashes and lengths.
- REPORT.md: `26083811d03dcee4b09de77ec12fac1af9b311b4b9ffb4d3c4590c4f99b11b6b`.
- SOURCE_PINS.json: `aca4574ba6c4e786caa46f8284833af18b160dc6a4281a3c6ec84ff0a361d132`. All 20 declared files match, including the current canonical draft, actual consumer source and dependency source.
- Independently hashed the existing quick-xml 0.41.0 crate archive to Cargo.lock checksum `e660451e55124f798a69a5af3f49ccfbefbd41910eefd25caf2393e1f3473ec1`. Read its three consumed members in memory and verified exact equality with the installed primary files and their declared hashes/lengths. No files were extracted or dependency code executed. The retained missing-checksum-file preparation failure is not a product result.

## Assessment

### Correctness and error policy: 0 findings

The current public getter performs attributes, flatten, first local-name find and then selected-value UTF-8 validation at `crates/oxml-core/src/xml.rs:460`. The successor specifies that same order inside the existing numeric helpers. It does not filter invalid UTF-8 before selecting a match, decode entities, skip to a later match or propagate formerly flattened iterator errors.

The actual `effect::optional_parse` at `crates/oxml-drawing/src/effect.rs:558` returns None for an absent or selected invalid-UTF-8 value, and preserves the existing owned InvalidAttribute payload on numeric parse failure. Its seven actual callers at `effect.rs:147` use i64 or i32. The actual `line::required_parse` at `crates/oxml-drawing/src/line.rs:840` preserves MissingAttribute before numeric parsing, and its two ordered calls at `line.rs:654` retain d-before-sp error precedence. The proposed local borrowing does not change these result types or their downstream validation.

### Lifetime and producer facts: 0 findings

Locked `quick-xml-0.41.0/src/events/mod.rs:287` ties attributes to the BytesStart borrow. `src/events/attributes.rs:508` stores that borrowed buffer, `:693` yields Attribute values from its ranges and `:486` constructs their values as Cow::Borrowed. The proposal nevertheless retains the matched Attribute locally and borrows through its Cow, which avoids relying on a reference to a destroyed wrapper or rejecting a possible owned value arm. No borrowed text is returned, saved in a model or used after caller buffer reuse. The numeric T is the same owned result of the existing FromStr operation.

### Actual consumers and layer boundaries: 0 findings

The selected helpers are existing oxml-drawing functions, with existing core local-name matching imports. This closes the source gap in a private helper confined to oxml-core without adding a new export, module, dependency, trait or generic parameter.

The actual shared theme routes are substantive: `crates/oxml-drawing/src/theme.rs:996` reaches line styles and `:1007` effect styles, with `:1124` and `:1202` parsing their captured models. Word uses that shared theme parser at `crates/rdocx/src/document.rs:27509` and `:52385`, while PPT's public theme getter reaches it at `crates/rpptx/src/lib.rs:8820`. These are source-reachable clients when the selected styles exist, not proof of activation in every document. Existing Word optional theme fallback and PPT propagated theme errors remain unchanged.

### Source, opaque data and ownership: 0 findings

The proposal changes only immediate numeric consumption. The public owned getter remains unchanged, as do persistent model strings, the separate legacy Word helper, exact-name/decoded parsing at `crates/oxml-drawing/src/line.rs:864`, raw child capture, namespace policy and Reader sequencing. It does not use model equality or removed allocation as Source authority. Other F303 package, capture and serialization-proof obligations receive no new credit from this pass.

### Controls and work claims: 0 findings

The proposed distinct controls preserve raw entity spelling, invalid-UTF-8 first-match behavior, malformed/duplicate iterator handling, error order and owned getter independence across event reuse. They require actual setup admission and semantic equivalence before allocation credit. They distinguish successful value-String materialization from remaining iterator duplicate-check storage, error strings and untouched model allocations. No all-parser zero-allocation, throughput, CPU, memory or causal bottleneck claim is made.

### Public surface and remaining closure: 0 findings

The no-public-API candidate is concrete at the two existing helper bodies. The alternative additive Cow function is explicitly unselected and requires separate API/design adoption. This review does not select it, compile its signature or grant its lifetime contract independent approval.

Actual implementation, borrow checking, old/current parser and error equivalence, source-bound work sensitivity and public activation remain pending. Root owns adoption and any final risk routing. Full F303, F286, installed/typing/package/WASM/schema/hash and consolidated numerical obligations remain intact. No status, gate, budget, API or scope was changed. This review ends here.
