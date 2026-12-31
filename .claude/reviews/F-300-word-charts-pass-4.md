# F-300, Word charts, pass 4

**Reviewed**: Working binary diff from `25e14ec4abc807641fc06d48449c4f91def2bb3e`, SHA-256 `4ff9fb13b7a1ffa133ac3540467b5b241f636fcb720e7525d525441fd69c83d8`. 24 tracked files, 3,506 additions and 197 deletions.
**Verdict**: FAIL. 2 defects, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D4, closing a generated fragment under a Strict chart owner changes the element dialect when a prefix is shadowed

`crates/oxml-chart/src/lib.rs:1817`, `crates/oxml-chart/src/lib.rs:1832`, `crates/oxml-chart/src/lib.rs:1845`, `crates/oxml-chart/src/lib.rs:1882`, `docs/hld/04-opc-and-packaging.md:768`

The first and repeat edits now work for the prior Transitional fixtures. The generated closure still selects Transitional constants when it must declare its own chart or drawing prefix. The editor leaves the qualified Strict owner and surrounding source in place. The result can contain a Transitional child in a Strict chart sequence, where the schema expects a Strict child.

On the exact installed Node package, a checked edit of an imported Strict chart part whose empty `q:legend` uses a producer-local `c` binding succeeds and saves a `legendPos` in the Transitional ChartML namespace under the Strict legend. The same Strict chart and edit without the unused producer binding emits a Strict `legendPos` by inheriting the in-scope prefix. Supplying a legend font on the shadowed case also emits Transitional `txPr` and `defRPr`. These are actual expanded names read from the serialized package. Whole-part canonical serialization and a scoped splice have different boundaries. The chart root, legend and neighboring source of this edit stay Strict. Resolve generated namespace closure in the qualified owner's chart dialect while keeping producer-local scopes, and cover the shadowed and unshadowed Strict cases with expanded-name readback. Workbook bytes and source attributes should remain unchanged.

### D6, superseded implementation fragments remain outside the worktree

`/private/tmp/rdocx-s100-f300-evidence/chart-format.rs:1`, `/private/tmp/rdocx-s100-f300-evidence/chart-formatted-axes.rs:1`, `/private/tmp/rdocx-s100-f300-evidence/chart-format-font.rs:1`, `/private/tmp/rdocx-s100-f300-evidence/chart-appearance-test.rs:1`, `/private/tmp/rdocx-s100-f300-evidence/pass3-sequence.rs:1`

These five ad hoc Rust fragments duplicate superseded implementation and test code. The progress record and current verification scripts or logs do not reference them. Remove the stale fragments during remediation. The build products, installed packages, fixture documents, discriminating probes, logs and native receipts remain active evidence.

## Spec/HLD mismatches

None.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- The exact installed Node readback passed the four prior Transitional fixtures. A producer alias remains the parent QName, locally shadowed conventional prefixes remain in scope for existing attributes, and new chart and drawing children have the expected Transitional expanded names. The replay edits the previously inserted scalars and leaves the original worksheet bytes exact. A separate repeat of the generated Transitional legend font also succeeded.
- The native test exercises the existing qualified scalar path by retaining names, attributes, quoting and spacing, then changing the value after reopening. The shared legacy data-only replacement entry point is still separate. The nine-case exact native log includes the namespace, child order, no-op, owner isolation and atomic refusal controls.
- D1, D2, D3 and D5 remain closed. D4's original Transitional failure is resolved and the Strict namespace composition above remains open.
- Exact native Word and browser parity replays and integrated gates are separate from this verdict. Only this review record was written.
