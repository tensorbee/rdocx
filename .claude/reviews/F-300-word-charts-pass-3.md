# F-300, Word charts, pass 3

**Reviewed**: Working binary diff from `25e14ec4abc807641fc06d48449c4f91def2bb3e`, SHA-256 `b54f4e84d820c819b0301aa164918b3c2e53e2851f497d0e525cdfe24a1b9626`. 24 tracked files, 3,353 additions and 197 deletions.
**Verdict**: FAIL. 1 defect, 0 spec/HLD mismatches, 0 smells, 0 nitpicks.

## Defects

### D4, a qualified chart parent with a producer-local namespace still refuses a scalar edit

`crates/oxml-chart/src/lib.rs:1784`, `crates/oxml-chart/src/lib.rs:1793`, `crates/oxml-chart/src/lib.rs:1840`, `crates/oxml-chart/src/lib.rs:2106`, `crates/oxml-chart/src/lib.rs:2207`, `.claude/plans/F-300-design.md:140`

The simple empty-parent case now works. The splice closure still checks both conventional chart and drawing prefixes as a prerequisite for every fragment. With the installed successor Node package, the checked bar value axis reopens and inventories normally when its scaling is an empty `q:scaling`, with `q` bound to the ChartML URI and local `xmlns:a="urn:producer" a:keep="yes"`. Changing only `yLogBase` then fails with “chart appearance namespace is shadowed”. The inserted `c:logBase` scalar uses no DrawingML name. An empty `q:legend` with the same producer attribute fails similarly when setting only its position. A valid `q:legend` with a local producer `c` binding also fails the known scalar insertion.

These parents have a single known, physically qualified ChartML identity. In the first two cases, the producer attribute can retain its exact binding while the scalar is inserted. In the last case, the inserted ChartML scalar can carry its own scoped name without changing the binding on the retained owner. Keep the authored-prefix requirements local to the inserted qualified names and preserve the bindings of retained material. A focused version of the current alternate-prefix fixture can bind an unused conventional prefix for a producer attribute and assert both the new qualified child and the unchanged attribute namespace.

## Spec/HLD mismatches

None.

## Smells

None.

## Nitpicks

None.

## Reviewed evidence and remaining gates

- D3 is closed. The insertion planner computes the child rank from the physical ChartML parent and sorts insertions sharing a byte offset in schema order. In the exact installed Node output, the bar series contains the point fills before the trendline, and the value axis contains the title and number format before text properties and crossing. The readback checks actual ordered XML children after the native transaction. Existing selected children are updated in place, and neighboring packages remain outside the selected edit.
- For D4, the exact Node readback also confirms that alternate-prefixed empty and expanded owners produce identical chart bytes for the ordinary supported scope, including the producer attribute and the new ordered children. The finding above exercises an additional valid namespace scope.
- D5 is closed. The shared Word edit filters empty font values before selecting the appearance transaction and again before axis or legend edits. The public red and green logs and native regression distinguish missing and existing formatting, and assert serialized byte identity for no-member font requests.
- The exact scoped native log records eight passes, including both note measurement owners, existing shared chart and workbook isolation, and ordinary appearance and opaque-markup cases. D1 and D2 remain closed. The legacy shared data-only editor still has its prior entry point. Scoped strict lint and the exact WASM Node chart test passed.
- Native Word and Chrome replays for this source are separate from this verdict. Only this review record was written.
