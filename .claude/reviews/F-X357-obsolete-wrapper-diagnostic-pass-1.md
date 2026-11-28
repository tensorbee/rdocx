# F-X357 obsolete wrapper diagnostic, pass 1

**Reviewed:** Actual Native35 compiler warning records and references throughout worker357 `crates/rdocx-oxml`, including existing tests and declared build configuration. All 13 runtime members authenticated under manifest `9de30852b5e8278f00f487262c9fcae169de0277d6585f30aa991530978b2422`. The inspected lower document, numbering, run_properties, styles and table files independently match immutable Source3 build pins. Styles remains `2265a789c7ed8445e1005fa15c8e81da588784629172fe31f9ebafc753b44598`. Source paths below are worker357 paths, at this exact lower-source epoch.

**Verdict:** 1 grouped dead-code defect under Q1278, 0 smells, 0 nitpicks. No reader/parser behavior defect established.

## D1, obsolete forwarding wrappers remain after real callers moved

`F-X357-Native-consumers-native35-results-20261128/LIB.stdout:232` through line 244 contains thirteen actual dead_code warning records covering fourteen symbols. The two section parser wrappers share one diagnostic. These warnings are distinct from the Native test's actual E0599 compilation error. Removing the unused wrappers is necessary for the eventual warnings-as-errors gate, not a claim that warnings caused this LIB101.

| Exact source definition | Reference finding and bounded disposition |
|---|---|
| `crates/rdocx-oxml/src/document.rs:12319`, CT_SectPr::parse_page_borders | Definition only. Remove private forwarding wrapper. Real reader uses parse_page_borders_with_styles_observation at line 11817. |
| `crates/rdocx-oxml/src/document.rs:12662`, CT_SectPr::parse_cols_start | Definition only. Remove private forwarding wrapper. Real reader uses parse_cols_start_with_styles_observation at line 11715. |
| `crates/rdocx-oxml/src/document.rs:13592`, CT_PageBorders::write_xml_role_in | Definition only for this concrete type. Remove private forwarding wrapper. Actual section writer calls write_xml_role_observed at line 13177. Other types' same-named methods are live and must remain. |
| `crates/rdocx-oxml/src/numbering.rs:1906`, parse_scoped_rpr_with_owner_bindings | Four genuine test callers, no production caller. Delete forwarding wrapper and retarget those exact callers as described below. |
| `crates/rdocx-oxml/src/styles.rs:5627`, parse_style_rpr | Definition only. Remove private wrapper. Actual consumers call parse_style_rpr_with_styles. |
| `crates/rdocx-oxml/src/styles.rs:6042`, merge_style_border_source | Definition only. Remove crate-private forwarding wrapper. |
| `crates/rdocx-oxml/src/styles.rs:6052`, merge_style_border_source_in | Referenced only by the equally dead wrapper at line 6049. Remove both wrappers, retaining the real observed implementation. Borders uses that implementation at borders.rs:697. |
| `crates/rdocx-oxml/src/styles.rs:6379`, merge_defaults_property_root | Definition only. Remove private forwarding wrapper. Actual calls already use the observed implementation. |
| `crates/rdocx-oxml/src/styles.rs:6870`, merge_defaults_property_wrapper | Definition only. Remove private forwarding wrapper. Actual calls already use the observed implementation. |
| `crates/rdocx-oxml/src/styles.rs:7039`, merge_defaults_source | Definition only. Remove private forwarding wrapper. Actual default writer calls the observed implementation at line 5462. |
| `crates/rdocx-oxml/src/styles.rs:7797`, parse_style_table_properties | Definition only. Remove private forwarding wrapper. Real parser calls the observed implementation at line 4454. |
| `crates/rdocx-oxml/src/styles.rs:8065`, parse_conditional_style_properties | Definition only. Remove private forwarding wrapper. Real parser calls the observed implementation at line 4566. |
| `crates/rdocx-oxml/src/table.rs:2220`, CT_TrPr::from_xml_with_prefixes | Definition only for this concrete type. Remove crate-private wrapper. Public from_xml and actual owner-binding/observed readers remain. |
| `crates/rdocx-oxml/src/table.rs:2914`, CT_TcPr::from_xml_with_prefixes | Definition only for this concrete type. Remove crate-private wrapper. Public from_xml and actual owner-binding/observed readers remain. |

## Preserve the actual test consumers

The numbering wrapper has real callers at `numbering.rs:7869`, `numbering.rs:7884`, `run_properties.rs:5234` and `run_properties.rs:5263`. The relevant test modules are explicitly cfg(test) at numbering line 5442 and run_properties line 4059. These tests inspect real retained namespace/attribute and property-order behavior. They must not be deleted or changed merely to make the wrapper unused everywhere.

The wrapper body at `numbering.rs:1912` forwards its four operands to existing `parse_scoped_rpr_with_observation` with ordinary=None. Retargeting the four calls to that same function with the identical four operands plus explicit None preserves the exact existing path. Equivalently, the actual styles-observed core takes those same operands plus ordinary=None and styles=None. No additional reader, decode, model clone or scope lookup is introduced by this mechanical call adjustment. Keep all test assertions unchanged.

A cfg(test) annotation would have a real consumer justification for this one symbol, but the helper is only a forwarding compatibility wrapper. Removing it and adapting the four existing calls is the narrower structural recommendation. No blanket allow or replacement wrapper is justified.

## Scope and preservation

All identified symbols are private or pub(crate), not public API. The public CT_TrPr/CT_TcPr::from_xml functions remain, as do other table types' live from_xml_with_prefixes methods. Exact-symbol and concrete-type reference searches found no non-test feature/target caller of these fourteen wrappers. The crate Cargo.toml declares no feature-specific source roster, and lib.rs has no generated Rust inclusion providing an unseen caller. This is a bounded repository-source conclusion, not a claim about arbitrary future source.

The actual observed implementations remain the single code path for ordinary None and active observation. Delete only forwarding definitions and mechanically adjust the four real test calls. Preserve public APIs, current decoder/write/error ordering, namespace/owner arguments and existing Source/Field semantics. No reader admission, model, output or provider behavior change is recommended.

No remediation or compiler rerun occurred. Actual Native35 has no artifact and fourteen dependent stages are unvisited. Strict warning closure and Native consumer qualification remain pending. Only this report was written, with no source, compiler, product, target, process, held-tree or stopped-work operation.

END. Review-only lease released.
