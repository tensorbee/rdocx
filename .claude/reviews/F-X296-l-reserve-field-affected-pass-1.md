# F-X296 L reserve and Field companion audit, pass 1

**Reviewed**: Readiness-authored reserve/ledger/three-control increment and two
Field companions, including the precise LF1 literal repair, in the frozen
`/private/tmp/s961-f296-l-reserve-implementation-preparation-1` packet.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in this affected source scope.
No compiler, formatter, Cargo, product parser/import, prototype or test runtime
was invoked. Candidate compilation and all15 proposed cases remain unperformed.

## Independence and exact boundary

The reviewer authored the earlier L source3 proposal. This pass does not
independently review or recredit that inherited implementation, original W3,
two original proving stubs or seven LT1-corrected regressions. Their exact source
is retained. Only the new Readiness increment and its actual consumer premises
are audited here. The source citations below refer to the complete retained
candidate under this packet unless another path is stated.

MANIFEST.json SHA256
`9edcfb116d9c17cf90f0ede21724ecb080f61edf34664f49e5a8446a5a1cf730`
authenticates all14 members. All11 SOURCE_PINS entries authenticate by exact
hash and size. Candidate document.rs SHA256 is
`7b610e1717a0f531ede187a8d810e919a11424c4c71f158a038e2bce9e674355`.
The retained original source3 document.rs remains
`ad99791ff8e3903c054854785f82b307d0f64b49764f600ac4dd3332814afc26`.
Comparison/revision are byte-exact before/candidate. The complete old W3 and two
source3 stubs occur exactly once, unchanged. The reserve/ledger and assembled
companion source chunks occur exactly once in the candidate.

## Real reserve operations and fallback

`crates/rdocx/src/document.rs:23408` through23418 and23826 through23975 add
eight fixed reserve observation sites. Each non-test arm keeps its original
Vec::try_reserve additional-elements expression and .ok()? boundary. Checked
row/control arithmetic still precedes the reserve at its actual original site.
In tests, the same real vector receives either that natural request or the
one-shot usize::MAX request. Its actual Result is observed before the same
.ok()? decline. No forced None stands in for TryReserveError, no fallible
metadata decline becomes a source operation error, and no new allocator,
resource ceiling, Source allowance or public API is introduced.

`crates/rdocx/src/document.rs:23373` consumes the selected fault only at its
real reached site. It keeps separate ordinary/requested sums and injected,
attempt/completed/error observations. Fixed checked additions retain invalidity
on overflow. Result observation at23389 records actual len/capacity before and
after the real call. A reserve attempt is not relabelled as an allocation.
No new maximum-capacity rejection changes the natural successful path.

The only new non-test inventory spelling at23169 names the existing returned
body-owner Vec before its same consuming find chain. It introduces no reader,
model getter or earlier mutable gateway. The existing temporary IntoIter still
finishes at the same statement boundary. The route/first-error/non-test traversal
semantics remain inherited from original source3, not newly qualified here.

## Capacity roles and ownership windows

`crates/rdocx/src/document.rs:23261` through23400 define fixed test-only rows,
seven live capacity roles and checked outer-element charges. Optional and
inventory high-water sums use the simultaneous recorded live roles. They are
not assembled by adding independent peaks. The charge sizes use the actual
route tuple, raw pointer, PhysicalCellNode, StoryOwnerSpan and StoryItemSpan
representations. Namespace/name/ancestor backing allocations within span values
are expressly outside these outer Vec charges.

The guards contain scalar role/generation/armed data only. They retain no model,
source, Arc, span payload or raw-address view. Declaration/drop order at23169,
23826 and23846 releases the actual local Vec before clearing its charge.
At23972 the moved child iterator has been consumed before the children role
clears. Returned route/output buffers transfer their role rather than being
reported dropped inside the helper.

`crates/rdocx/src/document.rs:40718` adopts the actual first-route inventories
while scalar route metadata is constructed, then drops the Vecs before their
charges. The caller adopts returned route/output charges, clears them only
when the corresponding buffers are discarded, and drops views before the
existing subsequent mutable/paragraph operations. The initial owner inventory
charge spans the real consuming owner iteration. Early decline/unwind unwinds
buffer and scalar guards. An escaped unadopted live role causes invalidity at
window end rather than a valid zero-retention report.

`crates/rdocx/src/document.rs:23334` refuses nested/invalid-site begins without
resetting the active window, checks generation advance, and restores the prior
fault on completion or unwind. End deactivates before inspection. Unfinished
attempts, pending faults, nonzero live roles, scalar overflow and abandonment
make the retained snapshot invalid. Inactive hooks preserve natural requests
and do not accumulate work. This is a bounded test ledger, not portable physical
allocation/RSS proof or a new whole-call memory budget.

## Actual new control contracts

`crates/rdocx/src/document.rs:97266` covers public scalar sites0..5 and7.
Each lane requires a real fault/error record, unchanged returned capacity,
complete old/current location and receiver model/parts equality, and the same
original scanner/nth counters and named mandatory work. Only explicitly named
new metadata passes may appear additionally. A separate ordinary root/window
then requires successful route/output activation and no fault/error residue.
A missing reached premise cannot earn a pass from None alone.

`crates/rdocx/src/document.rs:97313` confines site6 to the actual structural
Control helper domain. Its expected raw pointer sequence comes from the old nth
consumer on the same unchanged control, before the immutable view. It checks
real refusal, restoration and returned-buffer adoption/drop. It explicitly does
not claim public controlled-cell fast-path activation. Zero source-inventory
work in this helper-only call is not substituted for public scanner visibility.

`crates/rdocx/src/document.rs:97347` triggers its labelled harness panic only
after a real site6 reserve failure. RAII retains abandoned/invalid observation
and restores the fault. Separate explicitly synthetic unfinished-journal and
checked-scalar-overflow controls receive no allocation/error execution credit.
The following natural call must still succeed with a valid restored window.
All these are prepared assertions, not observed allocator outcomes.

## Field companion and LF1

`crates/rdocx/src/document.rs:97170` samples real retained Field owner IDs,
instruction/cache and source replacement pairs. Each independent root is
compared with its own held identity, not another root's newly allocated IDs.
Simple, complex, control and revision subjects require genuine retained fields,
the full old/current scanner/nth/work schedule, unchanged complete model/parts,
and no optimized metadata route. Actual callback/save/reopen checks remain due.
The real source_runs consumer is text.rs:18303 and traverses the existing typed
source axis. No next-ID probe or source-ID normalization was introduced.

Root's actual LF1 review SHA256
`a9c2facb07ec857914e8aafa34fd27e721d7b2172579cea2e462e8133070d0b4`
and original faulty companion remain preserved. LF1_ONLY.patch changes only the
unbalanced-instruction test literal to a nonempty fldSimple lacking instr.
At candidate document.rs:97231 the control still requires false typed admission,
then reached dispatch and exact old/current physical owner/source observations.
The actual locked existing text.rs:11514 missing-instr branch yields syntax=None,
and text.rs:11656 returns Ok(None) for that real header. Unlike an empty element,
this nonempty subject reaches the actual typed-dispatch call. The existing
candidate call at17966 sets the observation before that admission, preserving
the intended distinction between reached false and no constructor dispatch.
The later real scanner error and empty short-circuit remain separate controls.
No product parser or false-outcome assertion was weakened to repair the fixture.

## Not found and remaining gates

Zero additional correctness, source-order, ownership, privacy, work-predicate,
capacity-lifecycle or introduced control defects. Zero smells. Zero nitpicks.
No source or canonical file was modified. Only this private review directory
was written. There is no new actual reserve error, successful case, count,
artifact, output, provider completion or memory/timing result.

Root must reconcile this incremental private proposal with its actual current
worker without replacing current K/R/F302/F295 changes. Real typechecking,
identified producer/collection, all selected old/new scalar/Field/refusal/held/
reopen controls and observation validity remain prerequisites. Outer Vec charge
proof does not supply scanner internals, model/source/backing allocations,
allocator overhead or RSS. Original L/K/R and F295/provider/public/error/
resource/Source/F286, HLD and all original final numerical/native/SDK/typing/
package/WASM/hash/pixel/consolidated timing obligations remain unchanged.

Review pass ends with this file. Any remediation requires a separate author
phase and does not occur within this audit.
