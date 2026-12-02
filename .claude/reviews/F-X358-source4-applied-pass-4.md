# F-X358 Source4 applied microscope pass 4

Reviewer: independent Codex agent source19_affected_review. Source4 author: Source10. Review mode only. This pass covers the two Q1956 and Q1957 test migrations after the preserved failed Source3 check. It does not repeat clean Source3 EPUB review or qualify the full F-X358 implementation.

## Result

Defects: 0.

Smells: 0.

Nitpicks: 0.

## Authentication and boundary

Read Source4 HANDOVER first. Authenticated all 28 members of `.claude/scratch/F-X358-implementation-source4-20261202/MANIFEST.json`, SHA-256 `355c387396864e2897c3711d8388c37c329813502037d3aadbc0b2f54e8fca77`. Direct current-worker reads match both whole afterimages. Independently applied the two unique anchor replacements in memory and obtained the complete afterimages exactly. Their inverses preserve every other byte of both original test files.

Current branch is `work/f-x358-codex`, HEAD and retained Base `11b52ba62cc2a321667e669f3afc8729e813ef3a`. Existing dirty implementation paths remain present. Compared all 7807 current tracked content images and filesystem modes, all 355 crate inputs, all 29 configuration members and all five HLD images against the sealed after maps. The actual index-stage text is exact. Before versus after differs only in the two selected test files. All production is unchanged in this phase. Canonical plan remains 1545633 bytes, SHA-256 `0d9d19e3459ccfd821da856589816e3a9e2fbf206521da4dbb0157988c4dc488`. Current progress remains 20487 bytes, SHA-256 `722e58045a033ec87dcef3f9f5c76e1fd176e42e870cbe2a265cad7392b190e3`. F-X358 remains in progress.

## Affected source review

At `crates/rdocx/tests/regression_test.rs:44673`, assignment now dereferences the existing `properties_mut()` return. The actual selected owner is returned as `Option<&mut CT_Ruby>` by `crates/rdocx/src/paragraph.rs:1116`. Its existing lower accessor at `crates/rdocx-oxml/src/ruby.rs:558` returns `&mut Option<CT_RubyPr>` through `Arc::make_mut`, so this writes the actual selected Ruby's property slot using its current COW path. No additional clone, owner lookup, observer or API was added. The initializer retains `hps: Some(HalfPoint(10))`, signed `hps_raise: Some(22)` and the same default fields at regression lines 44674 to 44676. The surrounding ordinary text, annotation and base constants remain exact. Text extraction and reopened typed annotation assertions at lines 44687 to 44706, redaction assertions at lines 44712 to 44730 and split-owner/reopened-base assertions at lines 44737 to 44770 remain byte exact.

At `crates/rdocx/tests/integration_test.rs:23004`, `Some(22)` is the exact expected value of the unchanged getter expression immediately above it. `CT_RubyPr::hps_raise` is explicitly `Option<i64>` at `crates/rdocx-oxml/src/ruby.rs:85`, documented there as half-points. Removing the retired `HalfPoint` wrapper retains the exact signed value and unit meaning. The fixture already uses signed `Some(22)` at integration line 22968. No conversion, cast, tolerance, wildcard or optional assertion replaced the equality. Schema-order literal XML at lines 22979 to 22985, reopened owner path and content index at lines 22993 to 23000, actual base/paragraph text at lines 23001 and 23006, and aliased-source fixed-prefix publication at lines 23010 to 23026 remain exact.

## Evidence limits and remaining work

Source4 is uncompiled and unrun. The preserved Source3 actual CHECK session 12376, owned wait chunk 3e4f24, exit 101 and execution manifest `4f9beb5490a989012eee88f527a6732964567cf84b4227314d7ae0011ead739f` remain immutable. Static type and preservation review is not a successful compiler or runtime observation. A separately authorized same-four-crate check is next. G1, current-owner and property/lifecycle acceptance, REF, evaluator SEQ, full comparator, HLD, client/API, resource, provider and integrated final obligations remain pending. No LOCAL or whole-feature acceptance is claimed.

No source, progress, formatter, compiler, runtime, target or process action occurred. Review report written. Pass ENDED.
