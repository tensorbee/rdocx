# F-X366, implementation microscope, pass 1

**Reviewer**: Codex contract_360_fresh, actual nonauthor of agent331's Rust implementation. Previous independent contract work does not substitute for this implementation audit.

**Reviewed**: Immutable micro-input1, formal Base4f1cdc1de6554614eac608d66d3f85cae9e20c8a, complete Base-to-working patch across six existing files,1051 added and1 removed lines. Approved plan bff2e5bec76525cc2be5bb3f1e2a132168f09c5db2c5ce435a6bd280912ba5a4. This pass reviews no mutable worker state or later execution.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

0 defects found.

## Smells

0 smells found.

## Nitpicks

0 nitpicks found.

## Input identity and scope

All388 members authenticate against `/private/tmp/s961-f366-micro-input1/MANIFEST.json`, SHA256 58658125eb0bd5086a73858201960a6a7a3f0c552274caccd5bef48ae65666f0. All358 fixed compile inputs match the included source catalog. Owned patch SHA256 69b83f4dc6036a69d0ca6c90fb5e7d62489e02721ed7ad78c240ee18016349c5. Lower revision SHA256 0b149688251154c264de1a803c5b2b32d76f6f8f1e012162d118982a29eb01a5. Regression SHA256 6843dfe408587feb0dafe76b130558ea5371af5f4f82a2c5012c432526a08e07. The original regression file remains an exact prefix, with five new tests and their concrete fixtures/helpers appended. Four HLD paragraphs are the remaining changed files.

Source citations below are relative to `/private/tmp/s961-f366-micro-input1/source/`. Old equality refers to the included base revision file. No result or source identity is inferred from the author's later mutable tree.

## Correctness and exact equality policy

The complete `CT_Revision::eq` at `crates/rdocx-oxml/src/revision.rs:537` restores byte-exact old equality when only scope entry is removed and the changed paragraph operand is inverted. Kind, ID, author, timestamp, raw, content, legacy nested revisions, require_author and their short circuits remain exact. Prefix sorting retains full values and multiplicity. Original pending/read_context exclusions remain unchanged. None/Some and cache misses use the original Option/Arc inequality, negated to store equality, at `:435` and `:473`. The implementation does not replace ne with a new reflexivity contract, add Eq, fold reverse pairs or insert pending success.

Completed directional keys are actual paragraph allocation addresses. They retain neither owners nor Source allocations. The concrete borrowed revision roots and their stored paragraph Arcs keep those allocations alive throughout production recursive equality. Existing Field comparison at `crates/rdocx-oxml/src/text.rs:8652` borrows stored owners and caches. Its cached-result accessor at `:7331` may allocate a display String but does not construct a temporary paragraph key. Bookmark private boundary comparison at `:9613`, paragraph properties/raw/control/revision/Ruby/math descendants at `:17301`, and prior property/table/section owners retain their original compared policy. No reachable compared interior mutation or user callback was found. No hypothetical floating/NaN or general reflexivity assertion is manufactured.

## Scope, raw-key lifetime and panic/resource boundaries

Entry at `crates/rdocx-oxml/src/revision.rs:406` checks bypass, mutable metadata access and checked depth. Inactive descendants remain bypassed until their guards leave. Root entry resets completed metadata. No map borrow crosses the original recursive comparison. Lookup borrow failure executes the original operand, and post-comparison borrow/reserve failure returns the actual computed bool without insertion. `try_reserve` immediately precedes insertion at `:481`. There is no product key cap, new refusal or Source allowance. Successful storage reduces repeated work, while failure may retain the old expensive path.

Drop at `:500` clears the last active root on ordinary return and unwind. Production callers do not expose a borrow spanning guard drop. TLS AccessError uses fallback through try_with. An arbitrary TLS initializer panic is not caught, as the approved contract explicitly states. Ordinary HashMap growth, prefix reference-vector allocation and existing Field projections remain real additional work. Recursive stack use and universal timing/allocation bounds are not eliminated.

The critical R3 test at `:4539` declares left/right and inner_left/inner_right before entering outer. All four roots remain alive through the caught inner unwind, parent cache reuse, child-thread work and explicit drop(outer). The child thread likewise owns its roots outside its caught nested scope. This honors the raw-key lifetime premise across the ENTIRE outer context, rather than freeing compared inner roots after catch_unwind while leaving their addresses reusable. The final fresh scope proves recomputation after outer cleanup.

R2 active lookup-borrow test at `:4497` holds both actual revision roots and cloned paragraph Arcs across its outer scope. It preserves the seeded parent entry, exercises recursive inactive fallback without hits during the held borrow, then checks later completed hits and final cleanup. R1 true-result reserve failure at `:4452` uses independent equal paragraphs, actual usizeMAX try_reserve error, no insertion, recomputation and a later hit. The preexisting false-result branch at `:4395` remains distinct. Other scope tests retain directional true/false, same-address between-root edit, COW, nested/thread and caught-unwind assertions. These are concrete supported controls, not permission to use this private helper with arbitrary ephemeral roots or callbacks.

## Actual lower evidence and discriminators

Included original check/build records return0. Original five tests pass with45 asserted booleans. The separate old work test actually fails101 at its operand-count assertion:255 entries against8 independently inventoried directional pairs. It is semantic work RED, not compile/API failure or a timed-out result. The restricted inventory at revision.rs:4204 traverses both typed paragraph revisions and legacy descendants with its own visited owner set, asserts the fixture's restricted shape, and records paragraph pairs independently of the production cache. Test observation records operand entry immediately before the original inequality, not constant entry to an unbounded helper.

Fixed lower check/build return0, and the selected fixed artifact is0e24b36d63f5515510ff4c0fd977c8ceb8074d7ddcb7b19eaeda4a3549af1410. Exact listed membership13 runs to actual child0 with13PASS,0FAIL. All45 original observations match the old45 in order and value. Fixed current work is8 entries for the same8 pairs. Separate lower31 work remains31 misses with completed hits, not a public fixture count.

The initial controller parser exit1 is preserved separately from actual successful test child0 in LOWER-CORRECTED-CLASSIFICATION.json. It is not relabeled as a compiler failure, product semantic failure or another execution. Caught panic lines belong to asserted catch_unwind controls followed by PASS. These outcomes are consumed from authenticated records, not replayed by this reviewer.

## Native fixtures, OOXML and contract coverage

The appended literal at `crates/rdocx/tests/regression_test.rs:423004` is exact1815 bytes with SHA256 bd589f2d7ffbe0976a64d0fe5f89d1113eed5d8d0b941f0fe8f2fc4636dda30d. N1 at `:423058` invokes the actual current public rebuild and fresh Native reopen helper. The helper at `:423007` checks saved TOC title/page/anchor/PAGEREF signatures, exactly one matching reopened bookmark and its target text, then full main-part bytes after fresh reopen/save. It does not substitute OPC read-back for Native Document reopen or invoke a second TOC rebuild as an F359 acceptance shortcut.

N2 at `:423068` separately covers depths30/32, preserves an explicit missing-end refusal and bytes at33, and checks ordinary no-TOC behavior. Its depth33 assertion is a proposed existing opaque-boundary expectation, not blanket admission or a runtime result. N3 at `:423100` covers ins/moveTo, excluded del/moveFrom, hyperlink and control owners through existing APIs. N4 at `:423161` demands actual errors and package-byte atomicity for malformed ownership, duplicate bookmarks and exhaustion. N5 at `:423186` uses a real current run edit, a separately reopened retained Document and fresh save to distinguish current value from the old package. That retained Document is an independent snapshot control, not a claim that a live handle to the mutated Document retained authority.

No parser, serializer, Source membership, namespace, resource, Field registration or publication guard is edited. No prior Native/Field prototype file is ported. Public test expectations and their actual setup may still fail when executed. At capture Native lib/regression compilation and all N1-N5 outcomes are pending. This audit does not infer any of them passed. Source/current-model/foreign/byte controls likewise remain required. Their pending execution is not manufactured into a defect, nor accepted as GREEN.

## Structure and HLD intent

The concrete scope and its lifecycle live with the one substantive owning comparator in existing revision.rs. No trait, generic, module, public API, feature or forwarding framework is introduced. Tests use existing modules and regression entrypoint. The four HLD additions at `docs/hld/03-architecture.md:3199`, `04-opc-and-packaging.md:2488`, `10-bindings-spec.md:1435` and `12-testing-strategy.md:91` match the approved file list and current intended mechanism. They distinguish completed evaluated bools, local lifetime and optional work metadata from Source/writer authority and public output. They do not claim runtime gates have passed.

Correctness, contract, panic/resource, OOXML preservation, test provenance/discriminators and structure checks establish no defect, smell or nitpick in this frozen implementation.

## Pending acceptance and return

This zero-finding snapshot audit does not complete A1-A10 or genuine LOCAL. At capture public Native/reopen/neighbor/atomicity results, private Source negatives, meaningful compiled mutants, exact final restoration/rebuild, strict scoped gates and integrated qualification remain pending. The lower check result is not the full strict floor. Actual TLS-destruction or synthetic depth-overflow execution is not credited. All final Native/Python/CLI/Word/schema/Source/hash49/CI/SemVer/F286/RSS/timing/full verification and sprint-review riders remain due as specified.

The author may change Source during later authorized phases. Applicable review requires exact final hashes or an affected review of changes. This report covers only immutable input1 and its authenticated lower evidence. It supplies no live-tree approval or unperformed oracle result.

No Source edit, Cargo, executable replay, target mutation, canonical/status repair, approval or outside-review packet/seal write occurred. Only this permitted report was written. The implementation audit ends here and all ownership returns to Root.
