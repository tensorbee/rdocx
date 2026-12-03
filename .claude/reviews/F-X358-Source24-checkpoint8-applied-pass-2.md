# F-X358 Source24 checkpoint8 applied pass 2

Independent audit of the checkpoint7 to checkpoint8 repair increment. Defects: 0. Smells: 0. Nitpicks: 0. I did not author this F358 source, its tests or its execution preparation. This pass audits the four granted repairs and two added controls. It is not a full Source24 microscope, compilation result, behavioral qualification or provider completion.

## Basis and preservation

Read the complete checkpoint8 HANDOVER first, 8488 bytes, b2036abf5b8546a4f2c8fa177f53127089a98128dce97d2400cae47bd6b06014. Authenticated all45 members of the actual top-level-array manifest, 5023db700cfdbc0a6a6125abfa523811923d0ea0ed98cd35d40df688d3647f82. Read the complete different checkpoint7 applied report and WORK-EXPECTATIONS.md.

The immutable basis is .claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT8/SOURCE/. Source citations below name the corresponding frozen worker paths. Current text.rs is3236950 bytes, b3779284ac1aa3797d5e6ee30fb0eddfbe5b85c2fd540ac22d9be296190a13b6. Current content_control.rs is238384 bytes, b09bd33fe249f28c24614132a20e06cc8655fd5804e45e90870d83984bc21774. The unchanged sole canonical is1855133 bytes, adb70a4ca1e4030ee0a8309c63c2265112b50f02cdb8ba20edb58cb46f43ed0a.

Independently applied the two-file CHECK7-TO-CHECK8 forward and inverse unified patches in memory, checking every context/deleted line. They reconstruct the complete frozen sources in both directions. The7807 tracked and355 source inventories have the same keys and modes, with only text.rs and content_control.rs differing from checkpoint7. CONFIG29, HLD5, INDEX-MODES, complete INDEX-STAGES and canonical are byte-identical. All ten other owned source files are exact. The recorded Source23 boundary remains the basis for the other7795 tracked paths.

The complete existing text test module becomes byte-identical to checkpoint7 after removing only the newly inserted genuine fixture and two prospective controls. Other existing source files' test bodies are exact because their only possible increment is the content_control parameter modifier outside tests. This independently supports all21 original body equalities, including the original SDT and Q2155 cases. No old input, expected count, assertion or selector was adjusted to a learned result.

## Q2164 and Q2169

Only the two selected existing unit fields gain pub(crate) visibility at crates/rdocx-oxml/src/text.rs:6515 and6516. The struct remains crate-private, and its checked add at6776 is unchanged. This resolves the source-level visibility mismatch exposed by the actual checkpoint7 E0616 diagnostics without a public API or forwarding wrapper. A current build is still required to establish the actual compiler result.

At crates/rdocx-oxml/src/content_control.rs:3130 only the unnecessary mut binding modifier is removed from ruby_output. The operand type, function body, calls, actual old model and source/error policy remain byte-identical.

## Q2167 initialized copies and reached prefixes

copy_stored_ruby_publication_rows at text.rs:6863 now visits the outer vector before its optional reserve, accounts its actual destination capacity once, visits each reached source row, and accounts an initialized RubyFieldPublication only after its successful copy and push. copy_for_publication at6913 does the corresponding work at the actual path, run, property-occurrence and token-entry copy seats.

Each vector capacity uses the actual destination Vec capacity and concrete element width. Initialized metadata uses actual initialized element count and that same concrete width, without counting a Vec header as another backing allocation. The copied row/run widths include their real value headers, while nested backing elements are separate initialized storage. Token String bytes and actual destination String capacity remain separate units. No source spare capacity is substituted for a destination capacity.

A reached entry visit precedes the child copy that can fail. Earlier path, run, property, token and reservation work therefore remains counted if a later optional reservation fails. Initialized payload is charged only for the copy that actually succeeds. The checked add keeps invalidity sticky, preserves prior counter values on overflow and permits other actually reached units to continue. A moved value is not copied again to measure it. No second accounting walk, model parse, source search or forced allocation failure was introduced.

Independently derived the first control's formula from its literal writer-backed shape at75896 and the actual copier:

- Five vectors are visited: outer rows, path, runs, property occurrences and token entries.
- Nine entries are initialized: one row, five path steps, one run, one property occurrence and one token entry.
- Thus copy range_visits is5 +9 =14, with5 path_entries.
- Initialized metadata is sizeof(RubyFieldPublication) +5*sizeof(RubyValueStep) +sizeof(RubyPublicationRun) +sizeof(RubyPropertyOccurrence) +sizeof((RubyPublicationToken, Range<usize>)).
- The separate Text payload is four UTF-8 bytes for éAZ. Destination storage is the sum of the five actual destination capacities times their concrete widths plus the actual destination String capacity.

The source-spare-capacity change cannot affect those initialized counts. The empty outer vector correctly has one vector visit and no initialized payload or backing storage. The overflow case retains the actual destination capacity equation and other reached14/5/4 units without resetting the overflowing payload counter. These are source-derived prospective expectations, not executed numbers.

## Q2168 one directly metered consistency comparison

The repeated-registration branch at text.rs:4196 remains after the actual same live allocation and original map/length checks. Only its old plain-row equality is replaced by same_stored_ruby_publication_rows at6848. None registration still skips this new optional consistency work, and stored rows/maps are not replaced by a comparison mismatch.

The comparison visits fields in their existing declaration order: outer vector, path variants and payloads, Field ranges/options/scalar/runs, then each run's ranges, property occurrences, selected index and tokens. same_index, same_range and optional helpers at6642 account only the operations reached. same_value_step at6669 distinguishes the actual path variant, nested accepted-run variant and actual numeric index. same_token at6695 compares the actual token variant, byte length, UTF-8 bytes in order and preserve flag before the containing token range. A mismatch short circuits immediately. There is no derived Eq call followed by a second walk, no clone, no metadata copy/capacity debit and no source/model/XML comparison on this path. Ordinary derived equality is unchanged.

Independently derived the comparison totals from the fixture and actual producer, rather than adopting the assertions as an oracle. Its five steps are AcceptedRun(Run0), RubyContent0, Base, Run0 and FieldContent0. The real generated Simple producer records result Some at41530. The scalar producer at41829 records Generated and its real result run. The fixture supplies one paired bold property occurrence, selected index Some0 and one Text token with four bytes.

| Reached comparison section | Visits |
|---|---:|
| Outer length and row entry | 2 |
| Path length and five variant/payload checks | 11 |
| Field full/enclosing/opening/separate/closing/result/scalar/run length and entry | 15 |
| Run full/opening/properties/occurrences/selected index/token checks | 25 |
| Complete equal total | 53 |

The fourth-byte Z versus Y mismatch reaches the same50 operations before the later preserve flag and two token-range endpoint comparisons, so those three operations remain unvisited. A first AcceptedRun index mismatch reaches outer length/entry2, path length1, path variant1, accepted-run variant1 and actual index1, totaling6 visits and1 path entry. Equal comparison reaches5 path entries. No copied-payload, capacity or token-payload units arise from these comparisons. Sticky visit overflow preserves the independent path count and the old Result.

## Genuine controls and old boundaries

The fixture at text.rs:75896 constructs a real New Field with original bold cached run, changes its actual current cache to éAZ, embeds it under a real Ruby base and executes the existing scalar writer with actual model work. Its nonvacuity, row/path/run/property/token assertions precede work assertions. It does not create expected publication rows from XML or a later reader, fabricate Source facts, assign a map to an unrelated allocation or alter an allowance.

The copy control at75938 uses those actual writer rows. The registration control at76012 wraps the actual produced XML in one real Arc and passes the actual produced map. Its repeated Some call uses that same allocation. It checks the actual registry weak handle, preserves stored rows after late/early mismatch, retains None behavior and checks the original length error before optional work. All inputs remain genuine even though the generated map contains no original pieces. A map with no original pieces is not presented as Original authority.

The old register_result length and map errors retain their original order and text. Actual source/fact/map admission, Source roles, old parser and writer bytes are unchanged. No new getter, copied source, model parse or double walk is part of these repairs.

## Defects

0. The inspected Q2164, Q2167, Q2168 and Q2169 repair scope has no remaining finding in this pass.

## Smells

0.

## Nitpicks

0.

## Limits

Only this review file was written. No source, plan, progress, scratch evidence, controller, compiler, runtime, artifact, target, stopped task or held tree was changed or executed. All23 Source24 bodies remain UNRUN at this checkpoint. The earlier same-F358 Root68363 build failure is historical and supplies no artifact or behavioral result. The different Root36019 Source106 Native outcome is not F358 qualification.

The disclosed paired Simple, crop, parent-shell, stored retrieval, retained association, strict full current/source predicate, whole prior Ruby/alias and wider ancestor graph remain unfinished. They are not new defects invented for this narrow repair pass, nor waived by its clean result. Actual current focused compilation/catalogues/bodies and all provider/final gates remain required. END.
