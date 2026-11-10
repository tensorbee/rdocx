# F-X287, note custody microscope, pass 2

**Reviewed**: frozen v5 at `/private/tmp/rdocx-s961-f287-implementation-1/native-green-frozen-5`, against the actual immutable v3 audited in pass1. The affected increment has five paths,355 insertions and37 deletions. The full approved C1 contract and original59 literal A/G rows remain unchanged. This is an independent affected source review, not an audit of later author remediation.

**Verdict**:1 remaining source defect,0 smells,0 nitpicks. Retain finding ID D5. The other six source corrections were inspected, but that does not turn their acceptance criteria or the failed current cohort into PASS.

## Defects

### D5, root identity still depends on unused inherited namespace bindings

`/private/tmp/rdocx-s961-f287-implementation-1/native-green-frozen-5/source/crates/rdocx/src/comparison.rs:6283`

The new root-role branch correctly removes whole-body and relative-offset equality. It checks exact own endpoint bytes, then compares the arrays returned by `note_marker_endpoint_xml`. That helper supplies the ENTIRE `tree.source_scope` at6178 to namespace closure, including bindings not used by either endpoint.

The unchanged primary callee in the same snapshot, `crates/rdocx-oxml/src/document.rs:5039`, iterates every caller-supplied missing binding. It does not select only element/attribute prefixes. Thus an otherwise identical qualified root pair containing only its Word id/name attributes compares unequal when the edited document adds a valid unused root namespace declaration. Neither its own bytes nor its actual QName meanings changed. The unmatched path then sees the existing token and executes collision reallocation at6383, rather than preserving that same metadata identity.

This path is not removed by comparison input preparation. `comparison_input` at3441 clones and prepares each actual document independently, retaining its own main-part source. From-open namespace capture and `flush_to_package` retain current root declarations. No shared-root namespace rewrite occurs before custody reconciliation at1140. The adopted own-identity rule at approved plan139 does not authorize treating an unrelated unused root binding as a collision. Preserve actual used bindings, including namespaces on opaque endpoint attributes. Do not weaken pairing, root role, source admission or namespace validation.

The existing new root test edits body text and appends, but does not isolate an unused inherited declaration. The raw v5 root-case failure is retained below. It is consistent with an identity/alignment problem, but no captured internal transformation trace proves that this namespace comparison is its sole cause. The source counterexample above remains UNEXECUTED. No new fixture or runtime was produced by this review.

## Smells

Zero.

## Nitpicks

Zero.

## Pass1 correction assessment

All paths in this table are relative to the immutable v5 `source/` above.

| Pass1 ID | Actual inspected correction | Bounded assessment |
|---|---|---|
| D1 | comparison.rs4796 adds children/interior-whitespace checks to both non-root endpoints. Existing root checks remain. The inconsistency carrier adds admitted-open/list/raw-preservation controls. | The payload-deletion admission gap is addressed in source. Valid nonempty BETWEEN-endpoint reference payload and unknown/opaque preservation remain separate controls. |
| D2 | comparison.rs5244 inserts every positive current owner into the uniqueness set after owner resolution. Used-N bookkeeping remains separate, and root ownerNone is excluded. | Addresses N-lost and surviving-N competing bindings without inferring a root owner. The new distinct-interval case keeps two actual intervals and tests both resolution directions. |
| D3 | comparison.rs6364 skips endpoint rewriting when token/pair identities already agree. Real changes and relocation still use checked endpoint rewriting. | Addresses the unnecessary same-identity in-place namespace write. Actual native A still fails its later unrelated-comparison postcondition, so safe legacy comparison is NOT qualified and no exhaustive root cause is claimed. |
| D4 | comparison.rs5343 removes the premature duplicate reference scan before related stories render. revision.rs632 ordering itself is unchanged. | Initial full unit selection remains, and post-all-story settlement still reads actual references and refuses an absent destination with retained references. The actual related-story control now passes. No allowance or final-mark guard is relaxed. |
| D5 | comparison.rs6252 adds root-role own-metadata matching. | Whole-body matching is removed, but the full-scope closure comparison leaves D5 open as described above. Paragraph orphan matching remains unchanged. |
| D6 | comparison.rs5754 re-finds pairs inserted by this call and inserts subsequent pairs after their actual current ends. An insertion inside another actual custody interval refuses. | The written reversal is addressed without moving existing nodes or assigning an old-versus-new ordering rule. The new test fails at an earlier paragraph-mark guard, before relocation assertions, so runtime discovery-order proof remains pending. |
| D7 | integration_test.rs41678 takes the actual complete current main member and leaves actual notes unchanged before calling the whole-part helper. | Corrects the fragment-as-package premise. Its existing completed/invalid/no-op assertions remain, and the actual corrected case passes. |

The allocator extension uses the already parsed note tree and current destination tree for raw name censuses. Opaque occurrences reserve names without becoming custody. Every allocated B candidate, and a corresponding N only when actually renamed, is checked. The occupied-name-count-plus-one loop is finite with checked count arithmetic and the existing token exhaustion rule. Retired/renamed N census counts update after the actual edit. No new part read, persistent cache, synthetic N or authority assertion was introduced. The current related-story case includes both pending/N-lost and completed/retained-N states with independent B/N collisions.

## Actual runtime checkpoint, consumed without rerunning

Root separately executed v5. Actual early check0, build0 and exact38-case collection0 are retained. Integration execution returned101 with35PASS/3FAIL/0ignored, all recorded guards true. Outer exit1. Library transport, binding check and strict lint were not reached.

Raw authority is `/private/tmp/rdocx-s961-f287-implementation-1/native-green-5/integration-tests.stdout`:

- At116, actual retained legacy A fails unrelated comparison with `comparison acceptance does not reproduce the edited stories at body story item[1]`, at the post-format test line41823. Its later safe Accept assertion is not reached. This is not a new positive qualification or a changed legacy disposition.
- At122, the new root own-identity case fails comparison with `comparison cannot replace unlike body structures at body/raw[0]`, at post-format41899. Do not infer a sole internal cause from that message.
- At128, the two-lost-unit case reaches its open/list9/three-paragraph/existing-interval prelude, then receives `paragraph mark removal requires an adjacent paragraph` at post-format41972. The ordering assertions are not executed. This review does not relabel that earlier refusal as proof that the new cursor is wrong, nor as a passing order control.

The actual35 passes include the endpoint-interior, duplicate-positive-owner, related namespace/collision and corrected completed-interval cases. Preserve all earlier compile/setup failures, v3's28PASS/7FAIL and unexecuted v4. Local functional acceptance remains FAILED, independently of the narrower static defect count.

## Six-aspect coverage

- **Correctness**: remaining D5 above. No additional source finding in the inspected endpoint guards, resolved-owner uniqueness, full selected/unselected closure, actual staged reference proof, new insertion cursor or name allocator.
- **Contract**: no additional finding beyond D5. C1 roles, original fields, P votes, D/O provenance, root ownerNone, retained N and selected versus unselected transition rules remain. No new public API or legacy age-based refusal is selected. Actual failed positive cases remain blockers rather than scope waivers.
- **Panics**: zero new findings. New census arithmetic is checked, lookup absence produces a real error, and existing parsed spans/actual source checks bound endpoint accesses. The retained generic paragraph-mark refusal is not converted to success.
- **OOXML**: D5 distinguishes namespace semantics from full closure bytes. Endpoint interiors now refuse before deletion. Real relocation still closes namespaces and preserves payload, fields and opaque names. No parser/resource allowance or generic raw XML grammar changed.
- **Tests**: no additional source finding. Inspected all new/modified assertions and their public/native callables. The two new controls that fail before their promised later assertions remain explicitly unqualified. Product failures are not hidden by collection/build success or an aggregate pass count.
- **Structure**: zero findings. Changes remain in comparison and the existing integration carrier plus three already listed HLD files. No module, dependency, generic framework, public callable, persistent history or cache family was added.

## Exact authentication and formatting applicability

Frozen MANIFEST SHA256 `a491302af5bfc340946ab4b77d3dcc487bcaf737a82c7d7f33083d42e2b676c8`: all250 members match. Frozen inputs SHA256 `f058b6d007b49e06d70060f1e8a5ff29b7dead638abf7f825f6522cdcbd34c17`: all240 source pins match. Actual Root controller and frozen copy match `1ee5a66c4ba24382174f3df47e47c020907aedebdf81f434537b8ff010b04cbe`. Approved plan remains `d87375777af4e0635b24bd8112407195c2181398eb9d5b533ddbf03b5998592b`.

Pre-format comparison source is `f9342e77793cf95cf9b9a79d4b0a8796cd6a7a2e179cd5ab6400bc35ddbdca62`, integration source `49fea93e951ccd4865fa9a83295b596883e367c18f005ceb4bfcd8ef2b3b4c3b`. Revision/Python/CLI carriers and approved plan remain v3-identical. The five actual affected paths match the declared v3 correction scope.

The authorized owner formatter subsequently changed ONLY comparison and integration source. `native-green-5/FORMATTED_SOURCE.json` SHA256 `0d788f61f08a3bcb1759dde0cef23e6831cae2b090a694b11e545b5880ada3f4` binds before/after hashes and all240 copied post-format files, independently hash-checked here. The production formatting diff was read in full. It changes wrapping, trailing commas and equivalent braced closure expression formatting, preserving the inspected conditions, calls and values. The test projection after removing whitespace/commas is identical. No lexer/AST utility result is consumed or claimed. The abandoned review utility was stopped by Root and supplies no proof.

Accordingly the source conclusions apply to the authenticated post-format copies, with their own source hashes rather than a relabeled pre-format build. Retained current integration artifact is `ad1e5652b300e2769e40dc941d2eb5e46e9e43c146e5ccbbeb13bfab9362aa58`, library artifact `40dc27dca34d91d9b33f38a87f7d577e6c9824f3936b9fbc78db800f164b51f4`. The latter was built but not run.

Actual RESULTS SHA256 `8b726af752c6bc734bcff1f6caee33a2e23718c1cb3d6316c1a33ad44616fc05`, integration stdout `1ebb287a790588a8835594b682cc3ddbc1fb216fd656683d2c763f25b683ebc0`, membership `feeac4bbff05e7f11b98688f7f8184efd00f80adb262730c3efa60d12367a943`. Actual ordinary DEV/test evidence is not optimized, public installed or final-native evidence.

## Final debt

All original45A/14G, safe legacy requirements, new-output two Word-save families, both orders/selectors, maximum37-character names, current public artifact/held/fresh/reopen, SDK3.0.1 Office2019/2021 all-errors, package/settings/relationship closure, typing, WASM, deterministic hash/full and final sprint union remain. Q28 stays independent and unproved. No completion, scope waiver, new campaign or source repair is authorized by this review. Return control to Root for separate remediation and scheduling.
