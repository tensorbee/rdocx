# F355 birth capture source pass 1

Defects: 0. Smells: 1. Nitpicks: 0.

## Scope and authentication

Independent actual source assessment of Template's ended one-file core preparation. I assessed the preceding birth-capture contract and authored adjacent F346 proposals, but did not author this source or its tests. Those earlier assessments are not independent recertification here. Read this packet's HND first, complete before/prepared production code, new tests, directional diffs, source proof and roster records, selected F355 contract and the explicit shared-core feasibility exception.

Packet root: `.claude/scratch/F-X346-parser-positions-feasibility-20261122/core-producer-source/`. Manifest SHA-256 `1e11e54fae8018e4ee52d7bf2f8fcaacab9eff143d97d1d526826f43090a7f8a` authenticates all eight members. Before is 27308 bytes, `e603414b12f4ec2eadacd92684b01618cb18c3daa3f675ea55a11f06eaa02a76`. Prepared is 40905 bytes, `84c6992817e53883111ac2bff6cf5abfa8ac77e2b188b58e0ef9d282b6b1cc95`, and equals the explicitly authorized private-tree file by direct hash/byte comparison.

Both complete roster records contain5567 identical path memberships. Comparing their mode/length/hash rows gives exactly one change, core raw_xml.rs, and5566 equal rows. This verifies the retained roster comparison, not a new independent hash of every private-tree file. Reconstructed both directional patches in memory against their complete images: forward yields prepared exactly and inverse yields before exactly. Diff formatting need not match Python difflib's hunk grouping. Sources: packet `MANIFEST.json:1`, `TREE.before.json:1`, `TREE.prepared.json:1` and `SOURCE-PROOF.json:1`.

Below, P denotes the packet's complete `raw_xml.prepared.rs`. Every P citation resolves under that packet root.

## Finding

### S1. Exact next-row growth permits quadratic birth-metadata movement

At `.claude/scratch/F-X346-parser-positions-feasibility-20261122/core-producer-source/raw_xml.prepared.rs:304`, reserve_piece sets goal to len+1. When capacity is exhausted it calls try_reserve_exact(goal-len), requesting only one additional row at `:318`. Every nonmergeable piece reaches this path through `:291`.

A valid trim(false) capture containing many children with whitespace before their closing delimiter, such as repeated `<x></x >`, produces a new noncontiguous piece after each omitted whitespace gap. The real End projection creates both sides at `P:132`, and merge_capture_piece at `P:234` cannot merge across that source gap. Thus the vector can require a linear number of growth requests. An allocator providing the requested exact capacity and moving the allocation can copy growing prefixes repeatedly, giving quadratic cumulative row movement. This is a source-backed possible cost, not a claim that an actual allocator or runtime here exhibited it.

The legacy collector retains ordinary Vec::push growth at `P:218`, but the new birth collector loses that amortized growth property. The selected contract expressly requires counting growth/copy work at `.claude/plans/F-X355-design.md:671`. Its at-most2E row bound is not a bound on this repeated movement. The contract permits try_reserve_exact and does not explicitly require geometric capacity, so this is a concrete storage-growth smell rather than a claimed signature or error-policy defect.

Recommendation: select a checked amortized requested-capacity policy for this vector, retaining try_reserve_exact with additional=goal-len, width/isize checks and the existing new-metadata Pending channel. Reconcile any increased reservation/failure frontier explicitly before source remediation. No fix was made in this review.

## Same-loop behavior and independent views

The public addition has the selected four inputs and three result channels at `P:39`. Its private aliases expose only existing concrete standard/core types, with no new public type. Plain and mapped signatures remain at `P:12` and `:26`. Both call the same substantive capture_element_in at `:331`. No added lint allowance occurs in the diff. Existing mapped type-complexity allowance is unchanged.

CaptureInputView preserves suffix pointer/length, opening and BOM-displacement checks at `P:59` and `:70`. Legacy and birth begin independently, rather than validating by equal contents. Birth additionally requires trim(false), while expanded-empty mode declines proof through the common view. Event projection uses fixed two-piece stack storage at `P:94`. Legacy still pushes infallibly. Birth uses checked count/element-width/isize arithmetic and fallible reservation, subject to S1.

The real loop reads each event once, records legacy and birth before the old Writer match and preserves the same Writer/event/GeneralRef/error/buffer schedule at `P:354` through `:459`. The old mapped after-position evaluation on read Err is retained. New birth observation does not disable legacy. Arithmetic made checked in the shared projection returns unavailable geometry rather than inventing copied ranges.

Birth failure is retained before geometry/complete selection in finish at `P:323`. Pending stops birth growth, not old capture or legacy collection. Later unavailable geometry cannot erase it. Old reader/Writer errors return outer before finish. The explicit completion flag is set only after the matching end was written, while old successful partial EOF remains bytes with no completed birth window. Sources: `P:279`, `:323`, `:389`, `:452` and `:460`.

No new Source, Field registry, input role, allowance, normalization or second reader/Writer is added. This one-file stage does not implement F353's selected generic plain capture. Its common factoring and downstream integration remain disclosed future obligations in packet HND and `.claude/plans/F-X346-design.md`, Shared capture feasibility prerequisite. Normally compiled private core scope is explicitly selected by that exception, despite the earlier lower-only cfg(test) phase.

## Tests and qualification limits

Direct byte comparison confirms the entire old nine-test tail beginning fx303_borrowed_events_keep_capture_transcript is unchanged. Four additions reside in the existing cfg(test) module, yielding13 test attributes. No new module/file/binary or product observer hook was introduced.

The new cases at `P:497`, `:536` and `:598` exercise normalized event extents and borrowed emission, independent BOM/suffix backing views, absent legacy view, equal-byte foreign backing, trim/expanded-empty/wrong-opening geometry and incomplete EOF. The first compares real plain capture bytes/position, rather than assuming a desired normalized length.

The test at `P:650` seeds private failure state to exercise delivery/priority and outer malformed-XML error. It does not reach a genuine reserve failure or prove allocator-fault behavior. HND and SOURCE-PROOF correctly disclose that limitation. No test was executed in this review, and no compiler, strict lint, discovery or passing body result is inferred from these source assertions.

The author-recorded rustfmt exit0 is not a reviewer-run formatting or compilation result. New API/type/cross-crate callability and first actual test outcomes remain unqualified. Lower form observer, namespace suffix transport, successful paragraph/Field birth handback, current COW/emission association, metadata producer failures and funding remain separate.

## Activity and disposition

Read ordinary source. No source or shared record was changed. Only this report was written, after confirming its path absent and untracked. Direct metadata-only hashing, byte/roster comparison and in-memory patch reconstruction were used. No Cargo, runtime/test execution, target, saved helper/script, project import, controller, process record, probe, held tree or stopped alias task was accessed.

Return the one storage-growth smell for Root disposition. No other defect or nitpick is established in this bounded source pass. This is not SourceReady, provider availability, full F355/F346/B2 or formal/final acceptance. End review without remediation.
