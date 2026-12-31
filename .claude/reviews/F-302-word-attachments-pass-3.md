# F-302, Word attachments and alternative formats, pass 3

**Reviewed**: Working binary diff from `b56dce0069acdbc190df20ee9bb2559e036b7a83`, SHA-256 `17bd9c8289e2557f25ff7a4bee5bd5bbe6906674aaea481cb060d1e1d9429fac`. 18 tracked files, 2,625 additions and 26 deletions. This pass re-reviewed D1's ordinary attachment lifecycle and retained D2 and D3 controls.
**Verdict**: FAIL. 1 defect, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D1, an old reference can select a different attachment after shared relationship ordinals shift

`crates/rdocx/src/embedded.rs:105`, `crates/rdocx/src/document.rs:159873`, `crates/rdocx/src/document.rs:159896`, `crates/rdocx/src/document.rs:160198`, `crates/rdocx/src/document.rs:160224`, `crates/rdocx/src/document.rs:160235`, `crates/rdocx/src/document.rs:160372`

The new issuing-document and incarnation checks reject retired references in the original reproduction. An incarnation is keyed by owner, relationship ID and occurrence ordinal within that relationship. Removing one occurrence changes the ordinals of later occurrences sharing the edge. Retirement updates only the selected ordinal. For three imported, byte-identical `w:altChunk` blocks sharing one relationship, all three start with the default incarnation. After removal of ordinal zero, the prior ordinal two receives ordinal one and the default incarnation. It now matches all compared native reference fields of the prior ordinal one. An old reference to that middle occurrence can therefore select and remove the original last occurrence. Splitting the first occurrence into a new relationship during payload replacement can also shift the remaining ordinals.

On the exact installed wheel, I verified that the three genuinely shared text blocks inventory and extract, and that removing the first leaves two raw byte-identical blocks with the same physical owner, relationship and payload. The unsafe reference equality above follows from the native source. The Python wrapper has a separate document-generation guard. Add a three-occurrence native test for the shift with a byte-preserving refusal or an identity-preserving lookup of the correct physical occurrence. Keep the unaffected reference on another relationship usable.

## Spec/HLD mismatches

None.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- The exact native RED log reproduces the retired-link failure. The GREEN regression covers a retired link, retired AltChunk, payload replacement and restoration, identical replacement, and continued use of an unaffected link on a separate relationship. The internal reopen carries the live issuing-document and incarnation map. The shared-ordinal case above is a separate discriminator within that implementation. `crates/rdocx/tests/regression_test.rs:446622`, `crates/rdocx/src/document.rs:51793`
- D2 and D3 remain closed. The exact 13-case native batch includes the alias-retention, deterministic PNG, paired AltChunk and prior diagram controls. The exact installed Python case and WASM target check passed. Exact npm and Word/browser replays are separate gates.
- Prose and whitespace checks passed. No superseded source fragments were found. Only this review record was written.
