# F352 Q504 first-choice representation contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Independence and authentication

Independent assessment of Ruby's new supporting representation contract. I authored adjacent attempt-local producer support and its original pre-loss investigation, plus unrelated F362 private factors. I did not author this representation proposal or the selected first-candidate kernel. Those adjacent roles provide comparison context, not self-certification of this packet or its runtime.

Read HND first, full CONTRACT/PINS, the actual kernel/caller and encoded decoder, and corrected Q523 producer/caller material. All seven input pins and both output pins match byte lengths and SHA-256. CONTRACT is cce95e6f2f9c05b27468f71bcd5c45d788d9629090655781e62558138acba7cb. The requested report was absent. No source/live/target/Rust or new execution occurred.

C denotes .claude/scratch/F-X352-q504-first-choice-representation-contract-20261121/CONTRACT.md. LT denotes the pinned prepared text25880. N denotes pinned numbering4b715495. LD denotes pinned document0e1. Full paths are in the authenticated PINS.

## Shared policy and index semantics

At C:16 the proposed borrowed cursor has two concrete representations, with no heap ownership, trait or behavioral generic. Its lifetime parameter describes the actual slice/string borrow. The next_binding signature and algorithm at C:22/C:34 can return owner-borrowed strings without retaining event or mutable pool storage. A source implementation must preserve those exact owner lifetimes, rather than returning a borrow of a local pair Vec.

C:34 distinguishes physical encoded String positions from filtered pair positions. Actual N646 split_namespace_binding only strips leading NUL and splits the next NUL. N650 filters its None entries and preserves remaining order. Thus skipping bare/undecodable encoded entries while returning their original String index is coherent and intentionally differs from the ordinary pair-owner index. C:38 explicitly forbids interpreting the encoded index as a pair-output rank, pool identity or insertion index.

The one common first-prefix loop at C:36 retains actual first-match semantics, including a first foreign/empty URI. The old LT30972 kernel short-circuits internal presence before candidate traversal and otherwise uses pair position. The proposed Pairs cursor starts at zero and returns that same position, so the ordinary required index still addresses the exact original pair owner. URI return avoids a second selection without making URI equality part of choice.

The existing ordinary caller at LT30986 retains its actual declaration-presence computation, required deduplication and push. C:42 calls for direct tuple consumption with no index-only wrapper. It does not alter the event/value Result-producing owners or selected-output ordering. Internal declarations block external choice regardless of decoded URI, exactly as before.

## Actual-consumer gate and unavailable context

C:44 expressly keeps the enum/kernel source change blocked until BOTH genuine concrete consumers exist together. The ordinary closure is the actual Pairs consumer. The still-live original encoded slice is an available initial operand, but not a completed per-attempt effective candidate owner. The contract does not fabricate that missing consumer, accept unused variants/tests as delivery or call the initial slice the whole current scope after overlays.

The Q523 reference at C:9 correctly points to its corrected four-call inventory, including admit_reader_source with empty inherited/context operands. Pending FragmentNamespaceClosure indices remain a distinct selected-additions owner, as C:46 states. No implicit third representation, pooled equality adaptation or ancestor/resolver order is added.

This correctly separates a concrete representation proposal from actual boundary, candidate provenance, event overlays, predecessor and successful release. The blocked consumer condition is substantive and must remain in force during later source selection. No SourceReady or numeric scheduler result follows from naming these types.

## Lifetimes, work and errors

C:50 accounts cursor setup separately from real delimiter/prefix scan work and repeated-query cost. Neither form allocates a pair Vec or clones Strings. Existing encoded owners are independent of mutable interning. C:52 retains pool borrow restrictions and defers actual ABI/stack assessment instead of claiming an unmeasured fixed layout or whole-operation allocation bound.

C:54 introduces no new Result, parser, decoder, reserve, closure or reader. Existing semantic errors stay at their real owners. Lookup Some cannot release a failed attempt, and caller proof must distinguish unavailable context from known absence. Q514 is expressly limited to its selected observation failure owner at C:56, with no blanket metadata funding or suppression policy.

No concrete defect, smell or nitpick was identified in this finite contract. Future source/type/strict/meaningful bodies, both actual consumers and full context/release remain due. Only this review was written. No source/shared/live/target/Rust/controller/process/probe/held-tree action or new execution occurred. End of pass.
