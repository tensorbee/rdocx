# F-X387, Q2114 parent repair contract, pass 3

**Reviewed**: Concrete revision 3 Insert undo amendment at the end of the sole F387 plan, with operative revision 1/2 ownership, staging, traversal and work requirements retained. Independent changed-contract audit against frozen Source99 source. No source, plan, scratch, compiler, runtime or target changes.

**Verdict**: 0 defects, 0 smells, 0 nitpicks. The Insert bucket-presence gap from pass 2 is closed by the explicit original-presence state and reverse-order cleanup rule. This is contract approval for INT disposition, not an implemented repair or gate result.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Finding closure

The actual Insert branch at `../rdocx-s961-f-x387-codex/crates/rdocx/src/comparison.rs:12640` can create a missing field bucket. The amendment at `.claude/plans/F-X387-design.md:11683` now records actual original presence before entry/or_default. This supplies the missing distinction without cloning a map or metadata payload.

If the bucket existed, undo removes this insertion's record and restores its changed observation indices while retaining the original bucket, including present-empty. If it was absent, undo removes the inserted record and then the newly created empty entry. Reverse invocation order ensures later mutations have already been reversed before this creation undo. No unsupported invariant excludes preexisting empty buckets. The distinction restores the map values compared by GuardItem Eq, as well as record/index state.

The capacity rule at `.claude/plans/F-X387-design.md:11694` is truthful. Insertion into a preexisting Vec may expose capacity growth that remains after logical rollback. That reached allocation/capacity work is still counted. A newly created key/Vec later removed on undo also has real allocation and lifetime work. Logical restoration does not claim that exposure disappeared, while removed original buckets retain revision 2's moved key/record and retained-capacity Vec ownership.

The controls at `.claude/plans/F-X387-design.md:11702` cover creation followed by later root/host refusal, and insertion into preexisting empty and nonempty buckets at the private helper boundary. They require exact map presence, records, observation indices, displays and returned old error. Private boundary premises do not manufacture public Source authority. Existing validation Results still precede mutation.

## Retained composition and limits

Revision 2's whole-call journal and all affected ancestor displays before the unchanged root Eq remain operative. Original preorder source/budget/occurrence checks and full Eq seats are not reordered or replayed. Missing optional projection proof still produces no new descendant-first semantic error. Coordinates remain in their old epoch through every fallible old operation, then commit only after all root/host/consumed/metadata checks succeed. Every Result refusal reverses coarse metadata mutations and all staged displays before returning the original error.

Revision 1's actual same-scan physical/domain/part/stamp proof, synthetic-token ownership, sparse qualified produced-data transport, four-family positions and unchanged readonly fact indices remain required. No wanted guard/receipt completion, model clone, public API, Source role or allowance is introduced. All exposed journal/key/record/capacity/move/restore work and failed prefixes still use the existing units. The real sum-over-touched-guards lifetime bound remains explicit.

The deep-positive, changed outer-parent, later root/host, metadata lookup, unavailable proof, overflow and whole original issue425 controls remain mandatory. Actual implementation needs an independent complete applied review and current affected qualification. Diagnostic removal stays a separately preserved reviewed epoch. The amendment supplies no runtime, resource, LOCAL, provider, client, SemVer/F-X321 or final acceptance credit.

## Authentication and handback

Current canonical is 1,328,036 bytes, SHA-256 `363bd5102fc732bf3022fe5297d2737fb57a71c9c2c4c09c6924c621af2d449f`. Its first 1,325,537 bytes recover the exact prior canonical `0ce375ffaf434dbd1998f18c82b62bc18fb2d49dbe732feb9b2712734e2b1112`. Pass 2 remains `0849e210a91865425effb8da3459c7e36b721d41a8750d5b36eefc2d4836e138`. Actual Source99 comparison remains 4,229,765 bytes, `511ceec5ac102c459f4054e168b77c53d2813688c9ce5d68d3f5229feb5fac94`.

INT may adopt the concrete revision 3 amendment together with the operative revision 1/2 contract. This review itself grants no source or execution lease. END.
