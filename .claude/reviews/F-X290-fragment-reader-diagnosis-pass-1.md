# F-X290 fragment-reader diagnosis pass 1

## Classification

One confirmed fixture/setup defect, zero established production ordering defects in this bounded diagnosis. Invalid UTF-8 in an ordinary text leaf is already rejected by the mandatory story-item reader. It cannot serve as a fixture whose location and source reads succeed before a later independent typed fragment decoder fails. The earlier static review did not identify this failed premise. The actual failure is retained, not counted as reader-bridge coverage.

No source repair, compiler, product import, test, controller, renderer, native action or measurement was executed here. Only this report was written after Root granted its canonical write lease.

## D1, the malformed text fails before the intended reader boundary

Immutable source root is `/private/tmp/rdocx-s961-f290-production-preparation-5/final-source`.

At `crates/rdocx/src/document.rs:55699`, the control replaces the current content with a raw paragraph whose ordinary `w:t` text contains byte 0xff. It then unwraps `direct_body_item_location(0)` at `:55702`, assuming source names/spans remain readable. Actual execution fails at that unwrap with `Other("field instruction decode failed: cannot decode input using UTF-8: invalid utf-8 sequence of 1 bytes from index 0")`.

The source explains the exact earlier authority. `direct_body_item_location` calls the current main-source writer and checked layout at `crates/rdocx/src/document.rs:33107`. Its fallback at `:33119` invokes `full_direct_body_item_location`, which calls `scan_story_items` at `:13069`. The item scanner decodes every `Event::Text` at `:20753`, maps a decoding failure to the observed error at `:20755`, and only afterward calls `push_complex_field_instruction` at `:20760`. A plain text event does not avoid decoding merely because no complex field is active. The field-oriented error label does not prove the fixture contained a field.

The failed premise is the test's assertion that the current source path accepts this raw byte sequence. Preserving the mandatory reader error is correct. The production facade still obtains checked source and item facts at `crates/rdocx/src/document.rs:51303`, closes the fragment at `:51312`, executes the independent wrapped `CT_Document` reader at `:51321`, and only then considers the actual-owner bridge at `:51398`. No source evidence here supports skipping or reordering those operations.

## Actual reached and unreached observations

Evidence root is `/private/tmp/rdocx-s961-f290-production-preparation-5/runs/candidate-controls-5`.

`RESULT.json`, SHA-256 `5111c7eacb255cafb337b4155e20bf8da5621a214b08530e341f24926b660e51`, records ten unique passing cases before this failure and a true final source guard. The first pass is the corrected role/cache lifecycle case. The passing prefix includes the four original semantic assertions and the actual stale-owner control. These are their actual bounded observations, not full story qualification.

`case-10.stderr`, SHA-256 `08e15e768bfc86b54f5fed65ee83b5c8a462fedeced8a807437fe59f57f0b1f6`, locates the panic at Native line 55702 and records the complete error above. `case-10.stdout` records the exact test name and failed libtest outcome. Exit 101 is recorded by the parent result.

The control reached its initial successful layout and positive 7pt assertions at `crates/rdocx/src/document.rs:55693` through `:55696`. It did not reach the subsequent `story_item_source`, namespace closure, independent wrapped reader, expected InvalidValue assertion, positive-width measurement or post-refusal atomicity/held-cache checks. They are not implied by the early error. The final resource case and lint were not reached. The failed outer attempt remains failed.

## Finite source-supported correction direction

Preserve this raw failure as evidence of the actual earlier reader boundary. Do not rename its error to the intended InvalidValue, weaken successful lookup into any-error acceptance, skip the scanner, or count it as a bridge pass.

A narrow candidate for the intended separate discriminator is a UTF-8-valid internal raw paragraph containing a malformed known numeric run-property value, for example `w:sz/@w:val="not-an-integer"`, with ordinary valid text. This changes the malformed factor from character decoding to typed property decoding. It remains an internal negative, not accepted public authoring input.

The source basis is finite: `crates/rdocx/src/document.rs:17881` handles ordinary story event structure and only performs specialized typed-wrapper admission for its explicitly named wrappers. A normal run-property leaf does not enter those wrapper branches. In `candidate/crates/rdocx-oxml/src/run_properties.rs:594`, `RunMeasurement::decode` decodes known size values through `parse_integer_measurement`. `candidate/crates/rdocx-oxml/src/properties.rs:529` returns a typed InvalidValue for a nonnumeric measurement, with the actual element/attribute/value in the cause.

A successor must retain actual successful current location, paragraph kind, direct-owner status, source lookup and namespace closure assertions before calling the independent wrapped reader. It must require the real typed error from that reader and compare the facade's same wrapper/full message at positive width. Preserve immediate model/package bytes, prior completed layout identity and held output. No new permissive parser rule, Source allowance or production edit follows from this recommendation. The suggested fixture is unexecuted. If an earlier real authority rejects it, that is another failed premise requiring diagnosis, not permission to claim the later boundary.

## Adjacent resource control

The last resource case at `crates/rdocx/src/document.rs:55745` is a separate unexecuted control. Its initial positive setup and captured location are followed by 33 nested typed tables. The existing typed limit is 32 in `candidate/crates/rdocx-oxml/src/table.rs:90`, enforced through the checked model depth path in `candidate/crates/rdocx-oxml/src/document.rs:1479`.

Current main-source construction validates the actual model before source spans at `crates/rdocx/src/document.rs:28745`. `spanned_story_sources` obtains that current main source at `:30835`, before later owner fingerprint comparison at `:31045`. The source therefore supports requiring the current resource cause before a stale captured identity can win. The test independently derives its expected model validator error and retains exact error/current-model/package/held-cache checks at `:55764` through `:55787`. No actual setup success, resource error or atomicity result is available yet. No budget is increased or early reader bypassed.

## Pins and limits

Source5 manifest SHA-256 is `d97a174c7770578003c3e6ac319ce6b3c8673ea7572dae188641d50f7d17b23e`. Source map SHA-256 is `8d3013e3c309cdb4f47c7180e0f3169a9fbe0020ad52c3d4260b127a17fd81b4`. This diagnosis uses the immutable Source5 source and actual raw attempt, not a moving author tree.

No full source/type/public/native/SDK/hash/pixel/numerical/feature acceptance is claimed. All original bounds, first-error/resource/held semantics and final union obligations remain. No other defect, smell or nitpick is established by this bounded diagnosis. Root and the sole source author own the separate test-only remediation and affected verification. The review ends with this report and returns the canonical write lease.
