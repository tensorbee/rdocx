# F362 Q443 resolved guarantees contract pass 1

Independent finite assessment of Ruby's proposed factor. **Defects: 0. Smells: 0. Nitpicks: 0.**

I authored adjacent earlier currentness/shape and Body/Q443 supporting work. I did not author this resolved-guarantees proposal. This review checks the new pure factor and its exact caller storage/order obligations, without independently recertifying the prior source/runtime or full terminal.

## Authentication and scope

Read HND first and complete CONTRACT/PINS. Inspected the frozen installer/planner, binding traversal, context/merge adapters and RootBindingScope Drop. Authenticated all seven input and both output pins. CONTRACT SHA-256 is `cd07d5560905c0635e580043465f699393c7cf1511fce33b20e87c95ec969e79`. PINS SHA-256 is `ed9bfaa30060ac7033210719489fe5ffcbc08c28724ef2327be4ccd4448d5f15`.

Pinned sole F362c0427e875f380f94e2c2532574982bce033df00ba2d73448add77d9e3231a1d1/progress61657f10 matched at authentication. The relevant frozen text image is `3dc5e0536758aadf92efa69f1ba50557fc484da5e7b14d213c900c1df4497c31`. No live source or target was inspected.

T below denotes `.claude/scratch/F-X362-q443-currentness-shape-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs`. C denotes `.claude/scratch/F-X362-q443-resolved-guarantees-factor-contract-20261121/CONTRACT.md`.

## Assessment

The private two-input resolved_emitted_guarantees(scope: &[(&str, &str)], policy: u8) -> u8 is concrete and callable within text.rs. Its r/mc/wp membership fold and final mask are exactly the inline computation at T:510 through T:520. It borrows the already built effective scope and returns only bits. No Vec, Rc, String, Result, TLS operation, new public type or lifetime-bearing owner is introduced by the function. Zero/subset policy still masks the computed binding presence rather than replacing it, and the original three membership checks are not skipped merely because the mask is zero.

The installer integration preserves T:503's actual chronology: early policy capture, previous Rc and guard creation, EMITTED_BINDINGS assignment, snapshot clone, then scope Vec construction. Only the guarantees initializer changes. The caller retains scope through ROOT_BINDINGS.set and return, with scope dropping before snapshot. No flattening moves before installation, no extra snapshot/flattening is added, and no helper-local frame-to-bits wrapper destroys the Vec early. T:605 restores root bits before the previous emitted frame on guard Drop, as before. The proposal preserves that existing unwind/return behavior without manufacturing a new recovery guarantee.

The scope semantics are grounded in T:587's actual child-first/reverse-local prefix shadowing and implicit-w insertion. The vector borrows the immutable Rc chain while owning its own allocation. The foreign-wp policy reduction at T:454 remains in planning, so a later canonical child cannot recover a guarantee the root policy withheld. Late-w14 remains separate and is not converted into another omission bit.

The proposed second consumer is explicitly a future text-owned uninstalled semantic block. It captures policy from its own actual destination plan, builds its own caller-owned scope, calls the same fold and borrows destination in ParagraphStartContext. No private cross-module visibility is assumed, and no ambient getter or TLS installation supplies prospective facts. Actual plan/snapshot/scope work remains real, with no borrowing or context escape beyond that destination's lifetime.

Existing installed adapters at T:1170 and T:1313 retain their old ROOT_BINDINGS reads and conditional later queries. The merger at T:1548 still uses those resolved bits only for matching canonical declarations. The factor does not eagerly invoke bindings_for or w14 queries, copy their policies or move their work to context construction. The prospective uninstalled consumer retains its own genuine semantic planning and resource obligations.

The packet correctly distinguishes available finite factoring inputs from unavailable terminal integration. Existing scope, captured policy and installer permit this extraction without a new provider. The future uninstalled call site, actual current Body/root/paragraph chain, Field/source/map qualification and operation funding remain unimplemented and stopped. Saved106 evidence is not used to qualify this new factor or a full terminal. The proposed parity controls use genuine plans/guards and remain unexecuted.

## Categories and disposition

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The finite contract is suitable for Root's separate source selection, with exact caller storage/drop/TLS protection retained. No implementation or runtime success follows from this review. Full terminal/Body integration, SourceReady, Source/funding/provider/formal and final gates remain separate. Only this report was written. No source/shared/live/target/Rust/controller/process/probe/held-tree change or new execution occurred. End of pass.
