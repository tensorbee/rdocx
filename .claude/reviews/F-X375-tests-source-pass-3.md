# F-X375 tests-only Source assessment, pass 3

**Reviewed**: frozen tests3 HANDOVER first, approved sole plan, prior Source2 assessment, actual failed compiler diagnostics, complete three-call delta, affected Native helpers and assertions, pinned local quick-xml API and preservation/inverse records.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

W denotes `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x375-codex`. P denotes `W/.claude/scratch/F-X375-tests3`. This is an independent bounded tests-only Source assessment. No product repair or execution is authorized by this report.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Actual change and API

Independent hashes match HANDOVER `4d388a2cc562234068524af165ca0639f613b8a5074b57336b8e4840e777791d`, manifest `7b2b6da355acc0c6a7ada3c5688b83397079481b17703caf796a6225cfc85f5e` and current Native table `77e97a92ab8f3a54ddf1abcf095e5ba7deb4bca59ed5f6e039c6d1db5e718e3b`. Whole-file comparisons confirm the current Native file equals P/AFTER-src-table.rs and both integration/Python carriers equal their unchanged BEFORE and AFTER snapshots.

The independently read full BEFORE/AFTER Native diff agrees with `EXACT-THREE-CALLS.patch`. Exactly three receivers change: `reader.resolve_element` becomes `reader.resolver().resolve_element` at `W/crates/rdocx/src/table.rs:3744` and `:3888`, and the analogous attribute call gains `.resolver()` at `:3894`. There is no literal, assertion, predicate, namespace URI, event variant, fixture, expected tuple, selector, error or product-body change.

The worker Cargo.lock at line1453 pins quick-xml0.41.0. Its actual local source at `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0/src/reader/ns_reader.rs:120` exposes `NsReader::resolver(&self) -> &NamespaceResolver`. The corresponding `name.rs:870` and `:877` expose `resolve_element` and `resolve_attribute`. Their implementation uses the existing resolver with the element/default-namespace policy true and attribute/default-namespace policy false. This is the pinned API, not an assumption about a newer network version. The local source hashes match the packet: ns_reader.rs `7ab687c3e93b896554f5754bd7c76042664f01d23cbfacb99605725c7ecc4a35`, name.rs `f2ac828a48ca16d6d605949771d57a1eb00829a93a6556c682971cf5f28cb336`.

The namespace result borrows the reader's resolver and the local-name slice borrows the event QName, as documented and implemented at name.rs:848 and :858. In `row_boundary_order`, the namespace/local bytes are converted into owned strings during the current event arm before the next mutable reader call or buffer clear. In `row_boundary_assert_setter_controls`, namespace/local values are inspected within the current event/attribute loop and only owned attribute text is pushed into `tags`. Repeated resolver calls are immutable borrows. No borrowed namespace, QName or attribute slice is stored across a subsequent read or clear, and no namespace binding is guessed from prefix spelling. No additional lifetime or qualification issue was found in these corrections. Compiler acceptance remains unexecuted.

## Prior evidence and preserved contracts

The canonical plan hash is `d655b30917f18ae49a31da8e16503fcf875c6cd4dcbf1134dc66d997b3f6bc41`. Source2's different-author assessment is `.claude/reviews/F-X375-tests-source-pass-2.md`, SHA-256 `d4a61bd1637abddc877e6ebde4088c2c17deab9e25a67ad3698df0905e9ac0d2`, with0 defects/0 smells/0 nitpicks. That prior assessment's discriminator and scope conclusions remain applicable to this three-receiver correction. Its clean Source verdict was not a compile or admission result.

The actual failed check log `W/.claude/scratch/F-X375-base-run1/inner/check.log` hashes to `970741f82f51aee2a4c4696373508716a9be04b2feb761c39b71ccd941c9266f`. Bounded inspection of its actual compiler-message records confirms three E0599 diagnostics, precisely the two missing resolve_element calls and one missing resolve_attribute call at the corrected lines. The packet attributes session48713 outer exit1/check exit101 and two clean waits to Root's sealed failure authority. No selected test ran. This failure remains compiler/setup evidence, not semantic RED or fixture admission.

The complete delta preserves Source2's actual six setter directions, seven parsed controls, fixed control coordinates/raw ordinals and equal-ordinal ordering, qualified serialized payload, raw bytes, sentinel, one/many widths, original atomic-refusal and helper tie controls. It preserves the public saved-row and installed Python fixture bridge, including15 future create_new artifacts and the absence of a Python omission setter. The approved fixed-only fourth-argument zero-cell insertion control remains future work after product introduction. No API, finite F293 admission, strict omission rule, F376 context policy or F379 inherited-numbering scope changes.

P/INVERSE.json records exact recovery of Source2 Native `d5eeb0bcc9c2ab7a1ab7a11d69dcb1dce82c0209e00ebc7cb828f09b14015771` by removing only the three resolver receivers. Its whole-owned-insertion inverse retains original product and old test bodies in all three carriers. It records5131 catalog entries and other5130 files unchanged in hash/size/mode/mtime, including complete integration/Python files. These are attributed static preservation records, consistent with the full three-call diff and the directly compared files. This reviewer does not impersonate Root's whole-catalog authentication or rerun author scripts.

## Remaining gates

Future controller bindings must use this exact Source3 hash/catalog and derive assertion locations and byte offsets from the admitted current file. These edits add no newlines, so the inspected current assertion lines retain Source2 numbering, but source byte positions after the calls change. Any later formatting must be separately reconciled. A prior source guard or compiler-failure location is not a new semantic assertion witness.

Actual check/build acceptance, positive selector membership, valid-premise Base RED, fixed product GREEN, installed Python provenance/results, compiled mutants, scoped checks, HLD, clean product microscope, integration and all original final gates remain pending. No actual type pass, fixture/control admission, semantic RED, product fix, schema/Word result or completion follows from this review. The failed author metadata attempt is disclosed setup history and supplies no evidence credit.

Only this report was written. No Source, worker scratch, other review, plan, status or evidence was changed. No Cargo, import, AST execution, script/test, formatter, target access, process probe, policy or cleanup was performed. Review ends and ownership returns to INT.
