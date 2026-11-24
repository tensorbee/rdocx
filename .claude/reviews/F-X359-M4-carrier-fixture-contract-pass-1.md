# F-X359 M4 carrier fixture contract review, pass 1

## Counts and disposition

Defects: 0. Smells: 0. Nitpicks: 0.

The proposed test is constructible through the current private APIs and discriminates removal of the identity-only guard while retaining the model guard. Accept the bounded test-only contract for separately authorized preparation and independent changed-source review. No source lease, compiler/body result, M4 kill or restoration proof is granted by this review. Q381 remains an unexecuted fixture/evidence obligation.

Reviewed the complete Root-authored `.claude/scratch/F-X359-ordinary-recovery-20261120/M4-CARRIER-FIXTURE-CONTRACT.md`, SHA256 `45129899cb55599165a29e4c08f77986c70f26d293946975af90fca4ad02d5de`. Actual private Field authenticates as `1c9f5ee0cc0401c2daf2c8fe4e5ee76ee9a18a76cfcc9c1af54f0010c432a7d0`. Source citations below refer to `/private/tmp/s961-f359-ordinary-source1/crates/rdocx/src/field.rs`.

## Constructibility and discrimination

fragment_index takes a shared borrow of the captured TocProjectedRebuild and returns a new index owning its entries/endpoints while borrowing the same document_xml slice and current body. It does not replace the captured XML or model. Calling it twice on the same live capture can therefore retain two index objects simultaneously with identical XML allocation/length and identical entry.model pointers. No new public API, source pairing or carrier mutation is needed. See `field.rs:14306`, `:14307`, `:14320`.

TocHeadingFragment stores the actual producing index reference and the selected entry.model reference. fragment(0) derives both from its receiver. The proposed owner/source premises can be asserted directly with std::ptr::eq and length checks while both indexes and both fragments remain borrowed. No origin or model field needs to be overwritten. See `field.rs:13460`, `:13473`, `:13480`.

The selector first rejects index/XML identity, then separately checks entry.model before returning entry.selected. On the proposed fixture, both coherent positives establish an actual selected Some(7, Chosen), and the equal-model premise ensures that the independent model check cannot mask identity omission. With the identity rejection alone removed, either crossed call reaches the receiving entry's same selected value rather than None. The desired crossed assertion is therefore discriminating for this exact M4 variant. See `field.rs:14474`, `:14479`, `:14485`, `:14493`.

The existing helper captures/projects a real ordinary document. A single paragraph containing pair7/Chosen around Heading is consistent with the current already retained same-shaped-source fixture's positive inputs. The contract requires actual current Heading and named-pair premises, rather than manually filling an index entry or fabricating a fragment. See `field.rs:27145`, `:27165`, `:30858`.

The old crossed-source/model tests remain valuable independent negatives. Their separate captured operations change current model identity as well as index/source identity, so the model guard can still reject after the M4 identity check is omitted. They are not already an isolated kill of that omission. See `field.rs:30707` and `:30886`, and the contract at `.claude/scratch/F-X359-ordinary-recovery-20261120/M4-CARRIER-FIXTURE-CONTRACT.md:7`.

## Evidence boundaries

Preparation must preserve every original test and production byte, adding only the one named body in the existing Field test module. Qualify the unchanged desired body on current production before any separately selected M4 variation. If the first crossed assertion fails on a later variant, the second crossed assertion is not reached and receives no runtime credit. A missing capture, fragment, coherent positive or equal-model/XML premise is an earlier stage, not the intended identity-only kill.

Exact changed-source review, positive discovery, actual desired-body baseline, minimal production variant, first failed assertion and full-source restoration remain separate future phases. Future patch pins must follow the new test-bearing full source without changing production literals. No resource/performance, public API, formal feature or final-gate completion follows. See the contract at `:17`, `:21`, `:23`.

Only this fresh report was written. No source/test change, compiler, discovery or runtime action occurred. Review ended without remediation.
