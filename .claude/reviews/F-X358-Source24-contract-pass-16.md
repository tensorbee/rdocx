# F-X358 Source24 contract pass 16

Review mode, Root-authored revision 4.11 correction and retained operative routing scope. Disposition: 0 defects, 0 smells, 0 nitpicks. Pass15 D1 is closed at the contract level.

## Reviewed identity and scope

The sole plan is `.claude/plans/F-X358-design.md`, 1853990 bytes, SHA-256 `881b45f2d33612bef0174942549b1f6a85b19a85349db02fca811c868b032323`. The correction begins at line 10310. The preceding 1851203 bytes remain exactly the pass15 plan, SHA-256 `9c861ff36eeeb0d3a02caa18866704850a4c8633ad0ff3819ba200f50343f4ac`.

The proposal and correction authors are different agents from this reviewer. Frozen source references use `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT6/SOURCE/`, abbreviated `CP6/`. The source basis and original routing packet are those authenticated in pass15. This is a changed contract review, not an implementation microscope or independent reassessment of my earlier crop proposal.

## D1 disposition and retained closure

At `.claude/plans/F-X358-design.md:10315`, the correction explicitly supersedes the former namespace-transcript section and closer-specific control. Lines 10319 through 10322 prohibit both optional closer operands, transcript collection, helper caller migrations and hypothetical `Some` controls. The existing namespace helper at `CP6/crates/rdocx-oxml/src/text.rs:44443` therefore keeps its current signature, source-map behavior and old result. The future-only capability identified in pass15 is removed rather than justified by a test-only consumer.

The replacement uses the actual selected direct readers. `CP6/crates/rdocx-oxml/src/text.rs:30535` parses captured raw with inherited prefixes for paragraph inline controls. `CP6/crates/rdocx-oxml/src/content_control.rs:3725` does the same for recursive controls. The correction binds their facts to actual capture geometry at plan line 10324. It keeps canonical inherited Word namespace, alias, default namespace and valid local-shadow positives mandatory at line 10326. No namespace closer or second parser is inserted into those edges.

The wider body, table and placeholder `Some` graph remains required work. Plan lines 10331 through 10336 require a real product caller, complete owner path and executing copy events before additional transcript scope is introduced. They explicitly deny provider completion credit for bounded `None` migrations. This is a coherent scope deferral, not a coverage waiver.

The correction at plan line 10339 preserves the following operative requirements from the unchanged proposal:

- The substantive empty-row method has two actual selected consumers. The SDT branch retains its old manual `CT_R` with empty metadata at `CP6/crates/rdocx-oxml/src/content_control.rs:3393`, followed by the old capture at line 3400. It does not substitute the attribute-retaining empty-root constructor. Physical event attributes do not become invented synthetic model slots.
- The eleven SDT entry callers keep their explicit independent bag dispositions. Selected paragraph and recursive readers carry the real bag. Ordinary facade, body, table, placeholder and direct-test callers stay `None`. Numeric input-to-paragraph mapping, all-exit physical-root restoration, successful final SDT logical indices and old exhausted-iterator checks remain required. Removing the closer hook does not alter those direct reader mappings.
- All three paired Simple branches retain independent physical observations, complete own geometry and actual child indices. Full physical interior remains distinct from the selected cache range, including leading `fldData`. The existing registration at `CP6/crates/rdocx-oxml/src/text.rs:18825` precedes successful row commit. Empty Simple gains no fabricated closing event. Reached work, late registration errors and unchanged ordinary `None` behavior remain explicit.

Plan lines 10344 through 10348 preserve current/source separation, genuine positive completeness, old error priority and the prohibition on additional source authority, parsers, public APIs or observers. The correction does not silently enable old source-map flags.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Limits

No source, plan, progress, controller or target was changed. No compiler, Cargo command, runtime test or probe was run. The remaining implementation, wider ancestor closure and complete Source24 acceptance duties are not claimed complete. Contract acceptance does not supply a source grant or runtime success. END.
