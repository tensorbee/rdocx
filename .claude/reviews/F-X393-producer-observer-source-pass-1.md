# F-X393 producer observer source pass 1

Bounded observer/source assessment before fixed runtime, not final implementation microscope. Reviewed the approved observation allowance at `.claude/plans/F-X393-design.md:191`, adopted historical R1 provenance and the worker implementation-preparation snapshots. No runtime or source edits performed.

Verdict: 1 defect, 0 structural smells, 0 nitpicks.

## D1, extended arrays break the unchanged R1 representation projection

Worker `crates/rdocx/src/template.rs:6355` and `:6365`, with six-wide observation fields at `:6063`.

The two new real-producer channels extend every observation array from four to six elements. R1 correctly slices attempts/completed to the original four representation channels, but its repeat qualification compares attempts[..4] to the complete six-element repeat_ok array. Its equality qualification likewise compares completed[..4] to the complete equal_bytes array. These slice/array comparisons cannot be equal because their lengths differ, even when every value is zero. The fixed run will fail these common premises before the original representation-zero criterion.

Change only those two right-hand operands to repeat_ok[..4] and equal_bytes[..4]. Preserve the original four-channel premise and final zero assertions, and keep the new real C08/C12 channels separate. Do not zero or discard real-producer observations, weaken source/backing/caller assertions or count this source finding as runtime RED. No fixed runtime has run in this review.

## Other bounded observations

The author checkpoint full template image matches SHA256 `bb1b5fa4e33b206390d82d242f7ac5084be03aecec274e9b3e3fa870025d617e`. Its prefix through the byte before F393_R1_TEST_ONLY_BEGIN is 234097 bytes, SHA256 `509cebb4c7961af758896f2c6c287c72b87644d058466c1193e585f91672c388`, and matches current source at this assessment. This binds the reviewed observer callsites independently of any later tail-only R2-R6 authoring. The thirty literal edit records have a valid sequential before/after hash chain. The separately declared observer extension is additional to that chain, so no claim is made that the thirty replacements alone reproduce the whole candidate image.

C08 row4 observes the existing per-copy repeat immediately before its real importer selection at worker `template.rs:2054`. Attempt precedes the actual call, is_ok is observed from its returned Result, the original question-mark propagates failure, and completion reads the actual returned Source bytes before moving that Source into the existing importer. No finish_source call is added here. Completion means successful native Source production, not a fabricated owned parser/package copy or lower ledger event.

C12 row5 similarly observes the first real empty/required-paragraph repeat at `template.rs:2208`, preserves its actual Result propagation and moves its result into Scoped. This real first occurrence remains distinct from removed representation-only repeats. Neither observer manufactures a Source, role, input eligibility, allowance, fallback or getter. Scoped construction remains after successful existing production.

All observation helpers and callsites are Native cfg(test). Disabled helpers return before source-pointer/length or byte-comparison observation. The state is a fixed primitive thread-local record, with checked counters and explicit overflow, and the guard disarms on finish or drop. No observation allocation, hidden byte clone or new public surface is introduced. Equality and backing observations inspect actual live source/returned bytes. They establish only their stated native producer facts.

R1's disabled/enabled fresh runs compare actual replay bytes and independently retain candidate model/package, original package and current Source backing checks at `template.rs:6307` through `:6410`. These are successful no-tag replay controls. They do not yet establish disabled/enabled equivalence of failing R3/R5 real-producer paths or final public caller atomicity. Those prospective tests must retain actual first Result identity/order and caller state before claiming the plan's failure criterion. An enabled observation cannot relabel an earlier refusal as a completed producer.

Historical R1 before-state evidence remains the independently adopted section-free 0/1/8 batch and its actual final duplicate-carrier failure, not current fixed runtime. The plan explicitly separates its observed full-carrier units from lower Field demand, timing, RSS or broader eligibility. No old failure is promoted to current fixed evidence here.

After D1 repair and affected review, fixed compilation/runtime, the separately assessed R2-R6 tests, genuine real-copy/refusal controls, complete implementation microscope, restored meaningful mutants and all scoped/final gates remain due. This report grants no fixed success, performance, F393 LOCAL or F362 provider credit. End of bounded review.
