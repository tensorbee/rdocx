# F-X359 test observer API source, pass 1

## Verdict and independent scope

Defects: 0. Smells: 0. Nitpicks: 0.

The three proposed replacements use the same pinned quick-xml normalization implementation, XML version, entity resolver, expansion depth, return type and error path as the deprecated calls. Only the selected three existing test-observer expressions change. This is a source-only assessment of Q311, not source application, compilation, body execution, a strict warning-gate result or feature acceptance.

Root authored proposal1. I authored neither that proposal nor its historical Field source or prior runtime. I read its HANDOVER first, complete manifest and images, both complete directions, current plan/progress and shared registration, repository review instructions and the pinned dependency implementations. Only this assigned report was written. All other operations were read-only text/JSON/hash/stat inspection. No candidate parser, AST, compiler, import, function, test, probe, runtime, Root helper, process wait, Git/status change, Source/Target mutation or authority operation occurred. No held tree was accessed.

P denotes `/private/tmp/s961-f359-test-observer-api-proposal1`. Q denotes `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0/src`.

## Complete packet and byte correspondence

P/HANDOVER.md is `8272127a84d1213fa71fd6282453274f1ed745764bb93eb2760f288671168925`. Its complete membership is the manifest plus five regular payload files, totaling2823619 payload bytes, with no descendant directories. Every manifest hash, byte length, full mode and nanosecond mtime independently matches the actual payload. No unrecorded file or symbolic link was admitted. Evidence: `P/MANIFEST.json:4`.

The whole beforeimage is1407797 bytes, SHA-256 `58512a226045ccb6a71e5ba494f7c4e9c788db425c6ad7da7e70a8deecf7e19c`. The whole proposed image is1407905 bytes, SHA-256 `ee303ad57e8b69f7740da9aef4748434f8ebc230d7a0cf56e3d1b91a2afc1901`. Replacing precisely the three beforeimage `.unescape_value()` expressions with `.normalized_value(quick_xml::XmlVersion::Implicit1_0)` reproduces every proposed byte. Reversing those same three offset-qualified substitutions reproduces every beforeimage byte. Both complete unified directions independently regenerate exactly: forward12a64e6a and inverse7af1c1a3, each3625 bytes. Evidence: `P/MANIFEST.json:5`, `:17`, `:23`, `:29` and `P/FORWARD.diff:1`.

An initial reviewer utility assumed the new expression occurred only at the changed sites. The beforeimage already contains one unchanged identical normalized_value expression, so a global inverse replacement was an invalid utility assumption. Corrected offset-qualified inversion above succeeds. The complete supplied inverse was already exact. This is not a proposal defect, changed extra call or candidate failure.

All changed calls are inside the existing `#[cfg(test)] mod tests` beginning at `P/field-PROPOSED.rs.txt:26431`. The complete1010409-byte prefix before that module is byte-identical. Beyond that prefix, exact whole-image substitution proves all other production and test bytes remain unchanged. The three changed lines stay27107,27231 and27597. No production scanner, selector, capture/factory, admission, error handling, public API, namespace rule, test fixture or assertion changes.

## API equivalence at all three actual observers

The dependency is pinned to quick-xml0.41.0 at `Cargo.lock:1453`. The local public XmlVersion enum at `Q/lib.rs:87` exposes `Implicit1_0` at`:93`, explicitly representing absent-declaration XML1.0. The fully qualified proposed argument therefore names an existing concrete Copy enum value and requires no new import or feature.

The old method at `Q/events/attributes.rs:299` returns `XmlResult<Cow<'a, str>>` and delegates directly to:

```rust
self.normalized_value_with(XmlVersion::Implicit1_0, 1, resolve_predefined_entity)
```

The new method at that same file`:84` has the same receiver and return type, accepts `version: XmlVersion`, and delegates to the same `normalized_value_with(version, 1, resolve_predefined_entity)`. The proposed explicit argument supplies exactly the old version. Its shared implementation at`:144` preserves UTF-8 decoding, borrowed/owned Cow behavior, normalization and error propagation. No assertion relies on a changed decoder, XML1.1 mode, custom entity source, extra depth or alternate error conversion. The old deprecated method's encoding feature gate is not added to the proposal, and no dependency feature is changed.

At `P/field-PROPOSED.rs.txt:27107`, the property-position observer still resolves each attribute's expanded QName, requires Word namespace plus local id, unwraps the same Result and compares the same value to7. Short-circuit order and the actual reader/path/marker observations remain exact.

At `P/field-PROPOSED.rs.txt:27231`, the generalized expanded-QName observer retains the same namespace/local qualification, id comparison, physical offsets, unique markers and actual path assertions. The substitution changes only the deprecated method name and supplies its previous implicit argument explicitly.

At `P/field-PROPOSED.rs.txt:27597`, the public-marker observer retains its Word bookmark-element filter, per-attribute expanded namespace/local representation, same unwrapped normalized value converted into an owned String, attribute sorting and collected tuple order. Return ownership and entity/whitespace behavior are identical because the underlying call is identical. No weakened marker comparison or print-only replacement is introduced.

## Retained boundaries and findings

Q311's registration accurately distinguishes three compiler warnings from product parse failure, at `.claude/scratch/F-X359-progress.md:207` and `docs/sprints/CURRENT_SPRINT.md:2537`. The proposal removes the deprecated calls without suppressing warnings. No compiler has run in this review, so source equivalence does not become an observed warning-free build or execution result.

The earlier successful historical build and its original diagnostics, three actual bodies and13premise observations remain separate evidence for their earlier source epoch. They are neither requalified by this source-only pass nor rewritten to describe the proposed image. Current-provider port, full property contract, formal claim/implementation and all final gates remain pending.

Root must separately read this report, decide actual application authority and preserve the existing successful source/results before changing that actor. Affected actual compilation and separately authorized meaningful bodies remain later work. This report does not execute or qualify an application helper, issue a grant or imply current Source has been changed.

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

END and return the sole report writer lease. No remediation, application, confirmation pass or additional writer phase follows inside this audit.
