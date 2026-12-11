# F-X397, Q945 paired diagnostic source, pass 1

**Reviewed**: Active F397 packet F-X397-q945-paired-diagnostic-source1-20261125, all7 ordinary members, manifest SHA256 `1a7ad888cad8276256f48733d1275bb4cc8212b85aadfcbbba59faefec7277d3`. Actual document source9fd84cd14f4a37e4726c3bbfd3ead8846dca28dc4916f3dbcdce9ab58bc7bd69 against functional baseline28b645ca10dbf220f4ab75082fca311c56681f433db27f32a728aa3742fb0ca3. This is passive instrumentation assessment only.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. Source is ready for the independently granted one-primitive diagnostic qualification. It remains uncompiled and unrun.

## Defects

None found.

## Exact scope and behavior

Authenticated complete before/fixed images, CHANGE.diff, INVERSE.diff, source pins, prospective request and HANDOVER. Actual source matches the fixed image and all8 current guarded pins match SOURCE.json. The diff consists solely of five insertion hunks: one cfg_attr(test,track_caller), its10-line cfg(test) log block, one26-line entry block and two13-line failed-clause blocks. Removing those exact insertions recovers the whole baseline file. The other7 source/config/HLD pins remain exact, as do every existing primitive and Native test assertion. No product predicate, reader, return, branch selection or Result expression changed.

The test-only error constructor instrumentation at `crates/rdocx/src/document.rs:27604-27619` returns the same existing Error::Other. The caller location is an observation only. Direct invocations may identify the useful site, while ok_or_else/map_err function-pointer/closure machinery may report its shim. The HANDOVER accurately retains that limitation and makes no pre-execution assertion about the refusing predicate.

The paired-query entry block at `document.rs:27649-27674` borrows the actual before/after slices, current IDs and applied records already passed to this invocation. It prints body slot, actual path length, hyperlink index and old/new values plus actual other producer class/value records. It performs no owner search or alternate semantic projection. The named primitive's empty path is not promoted to a general owner-correlation proof.

The clause blocks at `document.rs:27699-27716` and `:27812-27829` run only inside the already-failed header/scope and normalized-byte predicates respectively. They print existing offsets, scopes, raw headers and the already-produced normalized image. They do not parse, normalize, read or evaluate either deciding comparison a second time. Existing readers and operation order remain the baseline's real operations.

Every block requires both RDOCX_POLICY_DIAGNOSTICS and the exact thread `document::fx397_query_masks_require_actual_value_flow_and_keep_opaque_ids`. All inserted logging and caller tracking disappear outside test configuration. The patch adds no shipping API, parser, serializer, getter, clone, preparation, field read, Source flag or persistent observer state. Nothing uses a diagnostic value to alter query selection or grant publication authority.

## Qualification limits

The existing functional primitive and six Native-save failures remain earlier failed observations. The passed opaque closed-mask consumer is not invalidated by this logging-only assessment and is not proposed for rerun merely to confirm it. This patch does not diagnose a particular internal clause until actual logs exist. No repaired comparison, successful save, ZIP export, original alias18, complete query correctness or full implementation microscope follows from source readiness.

REQUEST proposes fresh LIB, exact positive catalogue and only the named primitive body. Actual compilation and the original semantic frontier must be retained, including any earlier setup or diagnostic typing failure. No test expectation is changed by the patch.

## Smells

None found.

## Nitpicks

None found.

Only this canonical review file was written. No source, plan, progress or status changed. No Cargo, runtime, target, executable, controller or held/retired path was accessed. Return to INT for the finite grant. Review ended.
