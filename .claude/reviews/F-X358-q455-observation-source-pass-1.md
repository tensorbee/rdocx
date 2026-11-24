# F358 Q455 observation source pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Independent changed-source review of Field's fixed test observations and two additive bodies. I performed earlier Q455 source/contract/runtime reviews and authored adjacent selector facts, but did not author this instrumentation or its tests. Those ended assessments are context, not independently recertified code or new execution evidence. No source fix, Rust, formatter, body execution, live tree/target or shared-record change occurred.

Authenticated all19 members against078cf1f691509eb81b3fb0552d158e6f257b7f5fdf75e09fa1703194bfeb007c. Independently replayed all39 exact edits to recover the complete afterimage and reversed them to recover the complete beforeimage. Text6cd342da becomes007da992cb07a310b310c24f0dfa900f66a4433b395cb806b7cb328273a23fad. Full rosters have equal membership and only text.rs differs. Other5566 rows include unchanged regressionabea05de and Native EPUB. Removing TEST-ADDITION exactly once reproduces INSTRUMENTATION-ONLY and the complete393-test old tail byte-for-byte. All36 HOOK-SITES entries match their actual prepared source lines. Sources: `.claude/scratch/F-X358-q455-observation-source-prep-20261121/PROTECTION.json:1`, `EXACT-EDITS.json:1`, `HOOK-SITES.json:1` and full before/prepared snapshots.

## Source assessment

Fixed cfg(test) state contains only Copy numeric rows and an overflow bit. Hooks gate on the existing enable bool, update Cell state without dynamic storage, and use checked metric arithmetic that marks observations invalid instead of changing the query Result. Existing getter visits retain their exact note body and reset/Drop meaning. The guard separately saves/restores prior observation state. No Source/registry/work/limit input is queried or modified. Sources: `.claude/scratch/F-X358-q455-observation-source-prep-20261121/prepared/text.rs:9165`, `:9195`, `:9205`, `:9305`, `:9313`, `:9335`, `:10213`.

All eight real reserve sites have attempt hooks after existing numeric/capacity checks, result hooks on the actual once-only try_reserve_exact Result, and push hooks after actual insertion. The existing map_err/question mark remains authoritative. Hooks read actual len/capacity/element width and never grow storage or synthesize an allocator outcome. ReturnedOwners retains its real unconditional reserve, including count0. Calls, growth requests, Results and pushes remain distinct. Sources: `.claude/scratch/F-X358-q455-observation-source-prep-20261121/prepared/text.rs:9606`, `:9757`, `:9784`, `:9819`, `:10157`, `:10181`, `:10235`, `:10317` and their adjacent result/push hooks recorded in HOOK-SITES.

Named payload hooks follow real push/collect/clone/replace/append operations. The nested-cache clone is recorded before any later invalid-range None. Legacy row hooks inspect actual completed Vec or Some(Vec) results and return the same values with the same owners/Cow variants. None remains unmaterialized. Outside cfg(test), added scaffolding only names the existing result and consumes/returns it once. No second producer, selector, parser, clone or serialization was introduced. Sources: `.claude/scratch/F-X358-q455-observation-source-prep-20261121/prepared/text.rs:8200`, `:8210`, `:8220`, `:8560`, `:8747`, `:8818`, `:10202`, `:10402`, `:10412`, `:11570`.

## Proposed controls

The first new body establishes checked constructors, current child edits, typed Ruby and accepted-owner premises before observation scopes. P1 uses actual nonempty run/nested getters, P2 an actual borrowed-payload owned-row Vec. G1-G4 exercise real plan growth, completed stored comparison, accepted-owner ordering and actual Ruby annotation discovery. Positive reporting helpers are not called by tests to manufacture measurements. G4 is expressly shared-primitive qualification, not a forged Source or whole-public-caller certificate. Sources: `.claude/scratch/F-X358-q455-observation-source-prep-20261121/TEST-ADDITION.rs:20`, `:76`, `:100`, `:114`, `:126`, `:139`, `:169`.

Those positives precede first-body N0-N2 assertions. Root refusal requires zero reserve/push calls; byte refusal allows legitimate root/frame metadata while excluding literal/edge insertion; the huge later candidate requires actual earlier fragment/frontier pushes before refusal. Held debug/Paths snapshots and constructors are outside intervals, with held comparisons after guard drop. The second body compares disabled/enabled first Results on the same immutable flat input and arguments, then checks restored observer state and held model. Sources: `.claude/scratch/F-X358-q455-observation-source-prep-20261121/TEST-ADDITION.rs:185`, `:198`, `:212`, `:229` and FIRST-STAGES.md.

These are meaningful unexecuted controls. Their admission, growth capacities, zero observations and Result equivalence have not yet passed. Original393 test bodies/assertions/inputs/helpers and all five earlier lower Q455 bodies remain exact, with the sixth Native body protected by its unchanged complete row.

## Limits and disposition

Clean within this selected instrumentation scope. Separately selected compiler/typechecking, positive discovery and actual bodies are still required. Hook overhead and guard/TLS layout are real and unmeasured. Counts are named operation observations, not distinct allocator events, physical copy counts, live peak/RSS or a universal absence oracle.

No legitimate allocator-Err facility, synthetic error, forced ProjectionStop, unsafe/global allocator hook or memory stress was added. Genuine allocator-Err and related restoration/error-order runtime qualification remain pending. No warning-free result, semantic execution, SourceReady, funding/provider availability, public API, full B1-B4/formal or final acceptance follows. End pass without remediation.
