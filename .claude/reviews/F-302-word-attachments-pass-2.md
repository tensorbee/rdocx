# F-302, Word attachments and alternative formats, pass 2

**Reviewed**: Working binary diff from `b56dce0069acdbc190df20ee9bb2559e036b7a83`, SHA-256 `9ec426e9b9e368d41ab8cfa05d8d0ade369b2df0c928cceb1b92366bcc7f22ab`. 18 tracked files, 2,486 additions and 26 deletions. This pass re-reviewed D1 through D3 in the ordinary attachment lifecycle.
**Verdict**: FAIL. 1 defect, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D1, removal and reinsertion can make an old native reference valid again

`.claude/plans/F-302-design.md:119`, `crates/rdocx/src/document.rs:51787`, `crates/rdocx/src/document.rs:159720`, `crates/rdocx/src/document.rs:160155`, `crates/rdocx/src/document.rs:160187`

The new issuing-document check rejects references from independently reopened documents. It still permits an old reference to match a new occurrence in the same open document. In the exact installed wheel, inserting a passive relative workbook link, removing it, and reinserting the identical link at the same run boundary reused the relationship ID and emitted a byte-identical object, including the shape and object identities. Those observations establish equal inputs to the native reference comparison. The document ID survives the internal staged reopen. The stamp uses the object bytes, optional payload bytes and optional icon bytes, and the rebuilt relationship ordinal is reused. By that comparison the retired native reference resolves to the newly inserted link. The Python wrapper adds its own generation guard, so the native acceptance is identified from the source comparison rather than asserted from a Python call.

Keep native occurrence identity distinct across removal and reinsertion. Add a native control that rejects removal through the retired reference with byte-identical rollback, then removes through the newly issued reference. The existing stable no-op and unaffected-occurrence controls should continue to pass.

## Spec/HLD mismatches

None.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- The original foreign-document D1 control now refuses extraction, replacement and removal with stable bytes, including a paired text-box reference after reopen. The remaining case concerns a retired occurrence in the same document. `crates/rdocx/tests/regression_test.rs:446365`, `crates/rdocx/tests/regression_test.rs:446576`
- D2 is closed. The ordinary incoming-edge scan normalizes both target and excluded owner, and handles both package and part relationships. Aliased workbook replacement isolates the selected payload, and removal retains an aliased workbook and preview still used by another occurrence. The legacy reachability body stays intact. `crates/rdocx/src/document.rs:160265`, `crates/rdocx/src/document.rs:160377`, `crates/rdocx/src/embedded.rs:1291`
- D3 is closed. Preview reuse selects a minimum normalized part identity with stable source-name tie-breaking. The native and installed Python checks compare resulting package bytes across independent reopens of an input with multiple matching media parts. `crates/rdocx/src/document.rs:159655`, `crates/rdocx/tests/regression_test.rs:446531`
- The exact native RED log records all three prior failures, and the GREEN log records five passing ordinary cases. Independently ran the expanded installed Python attachment test body. The scoped WASM Node test, target check and Clippy passed. The exact Word and Chrome proof is a separate replay. Only this review record was written.
