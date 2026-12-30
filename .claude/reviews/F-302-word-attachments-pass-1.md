# F-302, Word attachments and alternative formats, pass 1

**Reviewed**: Working binary diff from `b56dce0069acdbc190df20ee9bb2559e036b7a83`, SHA-256 `9c9fecf55957d38df5373a8e5e80f2b8ba8bfeb0090ea7150575238ac76402c4`. 18 tracked files, 2,283 additions and 19 deletions. Scope is ordinary inert attachment and alternative-format handling.
**Verdict**: FAIL. 3 defects, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D1, native attachment references accept a foreign document with matching package content

`.claude/plans/F-302-design.md:119`, `crates/rdocx/src/embedded.rs:88`, `crates/rdocx/src/document.rs:160138`, `crates/rdocx/src/document.rs:160168`, `crates/rdocx/tests/regression_test.rs:446370`, `crates/rdocx/tests/regression_test.rs:446509`

The native reference stores the physical part, relationship, ordinal, and a fingerprint of the attachment bytes and surrounding object. An independently opened document with identical package content produces an equal reference. The validator therefore accepts a reference issued by the other document for extraction, replacement, or removal. The existing native tests expressly reuse an old reference after reopening and should instead obtain a new reference from the reopened document. The Python and WASM issuing-generation checks guard their own callers but leave the public native path unchanged. Add native issuing-document identity and verify byte-identical refusal with two independently opened copies of the same benign package.

### D2, removing a shared attachment can delete a target retained through a case-equivalent relationship

`crates/rdocx/src/embedded.rs:1287`, `crates/rdocx/src/embedded.rs:1296`, `crates/rdocx/src/embedded.rs:1307`, `crates/rdocx/src/document.rs:160240`, `crates/rdocx/src/document.rs:160337`, `crates/oxml-opc/src/package.rs:1200`

The incoming-edge helper used by the new replacement and removal paths compares the target spelling, while OPC part lookup uses canonical part identity. In the exact installed wheel, two ordinary workbook attachments with different relationship IDs were made to target `attachment1.xlsx` and `ATTACHMENT1.xlsx`. Both reopened and reported stored bytes. Removing the first deleted the physical payload and caused the second attachment to disappear from inventory. The same reachability predicate governs isolation during replacement and icon pruning. Use canonical part identities for the ordinary attachment transaction, and exercise shared workbook and icon paths with distinct relationship spellings and an unaffected surviving object.

### D3, existing identical PNG resources make icon relationship selection nondeterministic

`crates/rdocx/src/document.rs:159655`, `crates/rdocx/src/document.rs:159661`

The icon deduplication picks the first match from the unordered package part map. On the exact installed wheel, repeated independent reopens of one identical input with two preexisting byte-identical PNG parts produced both possible icon relationship targets after the same insertion. The affected output includes the owner relationship target and the attachment's public icon path. Select a stable ordered matching part and test repeated authoring of the same input.

## Spec/HLD mismatches

None apart from the native snapshot behavior tracked as D1.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- The authored package and passive link run paths, paired text-box block handling, qualified owner relationships, old caller separation and Python and WASM public declarations were reviewed. An independent installed-wheel probe inserted and extracted benign text blocks in body, table cell, header, footer, footnote, endnote and comment owners. The existing paired box regression exercises both modeled branches.
- Four scoped native tests passed. The installed Python and Node suites exercised ordinary payload bytes, passive metadata, disjoint physical owners, shared PNG and checked binding failures. Those cases do not establish correct native ownership across identical reopened snapshots or physical target aliases. Exact Word open was reported for the complete HTML fixture, with resave evidence pending at review.
- No superseded implementation fragments were found. The retained local builds, fixtures and probes serve active verification. Final integrated verification remains due. Only this review record was written.
