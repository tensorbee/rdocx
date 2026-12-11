# F-X301 Engine media-registry contract review, pass1

Independent reviewer: Codex, scope_successor_design_review. Actual packet author: cell_picture_review. Root selected the investigation/domain, not the detailed author source contract. The reviewer did not author this registry packet. This is a source-only contract review, not implementation microscope, runtime/omission qualification or whole F301 approval.

## Verdict

One defect, zero smells, zero nits. D301-R1 blocks the exact cross-module accounting callable closure. No runtime or compiler failure occurred. The separate key/base/capture, operation/error, retirement and private-policy design has no additional finding in this reviewed source scope. Those source implications remain unexecuted and are not approval of the new owner or F286 extension.

## Exact custody

Input `/private/tmp/s961-f301-engine-media-registry-contract-1` was held unchanged. Complete HANDOFF, REPORT, manifest and pins were read.

- REPORT.md SHA256 `2a0af492e3bcc26f563ce13ba1319e26b3c705b19c0454a29017d861199eff56`,33122bytes.
- MANIFEST.json SHA256 `8adaf8ff7e9a097a7430ac02ac8310872870ad81bef9d21e5c66d2a751346e44`,518bytes.
- SOURCE_PINS.json SHA256 `51404f61ff1dcb857ca0329d359191d533191fa9cad203e16b25422502038c6b`,5836bytes.
- HANDOFF.md SHA256 `b090b84e9fd6dabd026d5e7a4d2a4e25756ea42089dcd58b24bad5fc75e93c9b`,1479bytes.

All three manifest members matched exact sizes/digests. All18 current source/canonical/protocol pins matched at initial and final authentication. Current F301 plan is `5fb4a478976e10ca9c2238f4c21b4ca0495e0adb24991b618f3866ab15693064`,34985bytes. Current Engine source is `ad3168433d28927f90f288a8bfed392fff80b8c9a6f806781d3a79172837417b`. Current input source is `ea59c571f7693b9ddba1c2c22519cbb1f12698557e5881aa692904bb5bce63ee`. The Source16 Native document `2a632b788ba9f3242b5985f8207569c11e61d4bb1d4cb8b9fc02bbd4f39df8aa` is explicitly historical private-overlay authority input, not current shipping-source equality.

Only source reads and stdlib/file hashing occurred. No controller, product import, registry/fixture generation, parser, layout/render, compiler, tests, thread, native action, timing or measurement ran. No proposal or canonical/source file was changed. No prior F299, vector, sharing or derived-work review is recredited here.

## Defects

### D301-R1, exact retained accounting has no sibling-module callable

Citations: `/private/tmp/s961-f301-engine-media-registry-contract-1/REPORT.md:18`, `:19`, `:20`, `:54`, `:76`, `:141` and `:142`. Actual sibling boundary: `crates/rdocx-layout/src/lib.rs:7` and `:8`.

The proposed MediaRegistryBase is crate-visible, but its relationship_ids/media/missing_id fields in the concrete Rust declaration are private to input.rs. RetainedMediaRegistry and its try_for_images implementation are explicitly in sibling engine.rs. The required new logical reservation needs the actual BASE maps' lengths/capacities, String capacities and each actual retained image-data occurrence. That accounting is necessary to populate bytes/slots and enforce the unchanged aggregate headroom policy before retention.

No callable is supplied to read or calculate those private base terms from engine.rs. MediaRegistry::from_base is only a fresh-capture wrapper constructor, not an accounting interface. The existing public media() view belongs to MediaRegistry and exposes only its media map, not relationship-map capacity/keys, and constructing a fresh capture merely to inspect a base would add unrelated allocation. The complete input image-map size is not a substitute for the actual constructor-produced base map capacities or deduplicated media/sentinel metadata.

Required closure: specify one concrete crate-visible read/accounting callable implemented in input.rs, or another exact bounded visibility placement, that supplies the required checked base byte/slot scalars to the Engine's real enrollment caller without creating a capture, formatting a model, rebuilding the maps, exposing mutable base state or guessing HashMap allocation layout. Keep the explicit logical-versus-physical distinction, exact source/Arc request applicability, fallible optional enrollment and the original map algorithm. Engine should then store only the completed returned scalar terms alongside its own accessible snapshot charge. No public API, quota change or policy question is required to close this internal boundary.

This is a missing implementable source seam in the proposal. It is not an executed E0616, an invalid ordinary input, an allocation failure or a reason to alter any source/error/omission rule. The author must resolve it in a separately frozen successor with actual callable/caller and failure behavior before source implementation.

## Smells

Zero.

## Nits

Zero.

## Checked without additional findings

### Complete mapping key and fresh transaction capture

The actual current MediaRegistry constructor at input.rs161 hashes the missing empty slice, sorts full rows by bytes/MIME/key, resolves collisions by actual byte equality and wrapping IDs, and retains complete relationship/media mappings. The candidate's immutable base preserves this exact algorithm, including empty/sentinel and equal-bytes/different-MIME first-winner behavior. It adds no arbitrary hasher or cached ID installation. Its complete owned image-map key covers unused rows, MIME, full NUL/story relationship keys, map cardinality and actual immutable bytes. Pointer identity is only a byte-equality optimization, not Source authority.

The proposed from_base creates a genuinely new result-local capture every time. MediaRegistry Clone within one transaction retains its old shared capture semantics. scoped_to_part filters the CURRENT effective map, including already-scoped inputs, matching current input.rs109 rather than resurrecting global relationships from base. Actual related-story missing diagnostics/checkpoints/replay remain. Public method signatures and effective Debug field view are preserved. Retaining a complete base under a scoped wrapper is acknowledged as a real additional edge, not charged only as filtered rows.

The actual downstream uses borrow media maps for lookups. The contract does not use HashMap iteration as stable emission order or change collision assignment. Different original HashMap seed/order cannot replace the complete key/value check. Actual equality/output/collision controls still need execution.

### Actual operation and failure placement

Current measure_content4333 builds a registry after embedded/additional font loading and begin_layout. Current layout_transaction4765 does so after note labels and Source node registration. The proposed replacements preserve these earlier phases, and whole-layout retries4570/4597/4628 share only the immutable staged base with a NEW capture per transaction. It does not promote successful detached measurement to a whole-layout context receipt.

The candidate publishes only at actual successful boundaries. A failed stage drops without replacing the old last-successful snapshot. It correctly allows that old snapshot to have been retired by quota hooks already, rather than promising impossible owner preservation across a later error. A Retained label cannot resurrect a retired owner. Existing last_picture_draw_owners assignment6417 and result-local take remain the actual observation policy. The VML/header/footer hit at15743 still rebinds source and replays real picture owners and fonts into the new transaction capture. A base hit cannot authorize that independent cache.

Changing actual Word pair permission clears the new optional owner with existing work, while identical permission retains its existing no-op. Existing alias/font/context invalidation remains. Transfer4292 still runs the complete old permission/alias/paragraph/pending admission FIRST. Only an already-compatible Engine may then drop a stale media owner before moving, so a stale optional registry does not change the old Some/None transfer outcome. No model count/paragraph context substitutes for the complete image key.

### Cached reservation, headroom and old-work priority

Apart from D301-R1's missing callable, the reservation is explicit and does not pretend to be portable HashMap or RSS allocation size. It counts three actual map capacities/entry layouts, retained String capacities, the concrete base Arc request and image-data logical requests per occurrence, including sentinel. Per-occurrence alias charging is intentional and distinct from physical allocation multiplicity. No historical Vec capacity is reconstructed, and handles already in entry types are not added twice.

Actual old aggregate constants are64MiB/5216entries, with retained family and restart limits at engine.rs4068. Proposed new owner admission uses remaining actual old retained/pending/restart headroom and checked cached scalars. Queue/restart mutations preserve their original admission/eviction/error order and retire the NEW registry first if necessary. Restart installation reevaluates the old predicate after retiring the registry when it alone blocks old work. Actual restart entry calculation8160 is a constant-time max of existing vector lengths, not a new hidden map census. Publication does not allocate or introduce a returned error.

The proposal correctly leaves old-plus-new staged peak, scoped/capture storage, rejected snapshots, allocator/control-byte overhead and held output/context edges in physical evidence. Pending scratch was not previously a universal physical64MiB ceiling, and the proposal does not retroactively claim that. A reserve decline gives ordinary cold-correct output and no retained replacement. Memory acceptability, exact type/request applicability and boundary/failed-history behavior remain actual validation obligations, not source-proven RSS savings.

### Native authority, constructor census and endpoint extension

The current held Native startup authority uses a single installed OnceLock policy. The candidate extends that authority rather than introducing a lower global selector or environment mode. The constructor-bound private diagnostic field is immutable after binding, rejects rebinding/populated setup and causes an unbound reached route to fail setup qualification rather than silently selecting Normal. This new diagnostic method/field is absent from ordinary shipping API and has a separately recorded fixed cost.

The actual nine shipping Native document constructor expressions match the stated roster27835/27885/27950/27958/51434/51469/51507/51549/51653. The actual two retained slots, temporary/caller-only routes, Engine moves and absence of Engine Clone are distinguished. The six lower convenience constructors610/615/691/723/731/747 and test-only constructors are explicitly separate. A bound direct lower subject is not a claimed invocation of an unbound convenience wrapper. Any missed private route must remain a concrete setup/consumer gap. No reciprocal lower-to-Native dependency or second authority is authorized. F306's proposed third retained Engine is explicitly not present/approved in these source pins and requires its own actual census/composition.

The original omission investigation explicitly excludes Engines/results from the original font-only deciding workload. The candidate therefore names a NEW EngineMediaRegistry endpoint and its constructor/key/base/retain/carry/transfer/drop boundaries. It does not relabel one of the old25 or waive BindingPieces. Omission retains the actual necessary cold operation-local registry algorithm and fresh capture, while constructing/carrying no new retained key/base owner or surrogate. Original25, NativeAll/PythonAll closures, calibration, first errors and mandatory outputs remain unchanged obligations. New activation/control/calibration cannot be invented from an engine-unreached font-only subject or a renamed old receipt.

## Retained implementation and final gates

D301-R1 requires a bounded author successor, not source remediation during this pass. The separate ordinary representation and F286 registry/constructor/All composition must be reconciled into their actual canonical plans before implementation. All source/config/field census/inverse provenance and genuine nonempty Normal activation, complete-key misses, fresh ordered picture capture, nested scope, failed-history/quota retirement, transfer/permission, held outputs/drop and actual cold-versus-hit work controls remain unexecuted.

The new owner must still satisfy original output, Source/Field/private/30-ID/error/held/lifetime/absence/history/calibration/RSS and consolidated numerical gates. The known302-byte LocalCell and28-ID BindingPieces failures remain. NativeAll/PythonAll held gates are not passed or repaired by this proposal. No new threshold, runtime allowance, user choice, whole-story completion or recredit of unrelated F299 follows.

## End of pass

This pass ends with this private review report. No candidate or source fix was made. Root owns successor adoption and every implementation/runtime lease.
