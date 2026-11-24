# F358 B1 single-owner source pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

Return the snapshot for the HTML formatting defect below. No source application or qualification is recommended before normal remediation and independent reassessment. All compiler, runtime and full B1-B4 gates remain pending.

## Independence and authenticated scope

Model authored this B1 delta. I authored adjacent B2/P12 work, which is comparison input only and is not independently recertified here. This assessment covers the actual new B1 changes and declared fixture migrations. Only this report was written. No live tree, target, compiler, test, formatter, controller, process probe, network or held tree was accessed.

Read HANDOVER first, then the migration/fixture mapping, complete directional diffs and affected snapshot contexts. Authenticated all50 sealed members under manifest `5ddab7d45113b9a99adc8b5905b2331f49f8c9c53c13458f60245e7795db0e3b`. All18 before/prepared image pairs match their recorded hashes. Both17-file directional diffs independently reconstruct the complete destination images. Before5567 rows exactly match the accepted B3 runtime roster. Candidate membership/modes remain identical, with exactly the17 declared changed paths. Source: `.claude/scratch/F-X358-B1-single-owner-source-prep-20261121/MANIFEST.json:1`, `AFFECTED-FILES.json:1`, `BEFORE5567.json:1` and `CANDIDATE5567.json:1` in that same packet. This authenticates saved inputs, not a new live comparison.

Recomputed all77 protected function windows. Exactly the declared three differ: the two inline-owner witnesses and disposal construction/count. All others retain their exact window hashes. The frozen source is uncompiled and unapplied. Source: `.claude/scratch/F-X358-B1-single-owner-source-prep-20261121/PROTECTED-SOURCE-WINDOWS.json:1`.

## D1. Outer HTML tags defeat explicit Ruby-child formatting overrides

The new Ruby branch runs inside `emit_run_contents`, after that function has opened the outer run's semantic tags. It then calls `emit_run` recursively for base and annotation children with the resolved outer properties. Child merging correctly selects explicit child values, but cannot cancel the already enclosing tags. Sources: `.claude/scratch/F-X358-B1-single-owner-source-prep-20261121/prepared/crates/rdocx-html/src/emitter.rs:317`, `:325`, `:347` and `:429`.

A concrete supported current model is an outer Ruby run with bold=true and a base run with bold=false. The outer call opens `<strong>`, then the child call resolves bold=false and emits no strong tag of its own. The base nevertheless remains bold inside the outer strong element. An annotation child with italic=false under italic=true has the same problem. The existing CSS helpers emit tags only for true and supply no corresponding false reset. Sources: `crates/rdocx-html/src/css.rs:112` and `:195`.

Preserve the actual child override semantics by reconciling the Ruby structural dispatch with the scope of outer run wrappers. The existing Field path already dispatches structural content before opening ordinary run tags, demonstrating the relevant current separation. Add focused base and annotation explicit-false controls alongside inherited-true controls. Source: `.claude/scratch/F-X358-B1-single-owner-source-prep-20261121/prepared/crates/rdocx-html/src/emitter.rs:293`. This is a source-derived counterpath, not a measured runtime result.

## Remaining delta and declared expectation changes

The side-vector/base-range removal preserves the existing inline parser/owned writer, actual source-fact/COW representation and legitimate Ruby transcript containers. `write_owned` still calls the substantive private start/body/end sequence. The lower resource/clone/current discovery routes retain real inline child traversal. Independent marker/control/revision/hyperlink remapping is not removed with the obsolete Ruby span handling. Sources: `.claude/scratch/F-X358-B1-single-owner-source-prep-20261121/prepared/crates/rdocx-oxml/src/ruby.rs:531`, `prepared/crates/rdocx-oxml/src/document.rs:2002` and `prepared/crates/rdocx-oxml/src/text.rs:18255` in that packet.

Q451's typed scalar override now has an actual run-owned complete-explicit Ruby, a meaningful pre-override changed-default namespace assertion, then owner1-to0 retirement and absence of its payload. The preceding genuine legacy raw input stays unchanged. Q452 adds the required second containing run, explaining six run visits while retaining64 Field visits. These are expressly selected source-oracle changes, not executed REDs or baseline changes. Sources: `.claude/plans/F-X358-design.md:1390`, `:1394`, `.claude/scratch/F-X358-B1-single-owner-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs:49769` and `prepared/crates/rdocx-oxml/src/ruby.rs:1148` in that packet.

Markdown uses actual base-run pieces and reference lookahead, while RTF/ODT/EPUB add format-specific base fallbacks. Native template pairing now follows actual current/frozen inline children and retained payloads. Their real allocations, pairing/copy behavior, source correspondence and complete consumer compilation still need qualification. No free-work, annotation-roundtrip, actual fixed GREEN or stronger exporter promise is inferred. Sources: `.claude/scratch/F-X358-B1-single-owner-source-prep-20261121/prepared/crates/rdocx-html/src/markdown.rs:1127`, `prepared/crates/rdocx/src/template.rs:396` and `MIGRATION.md:15` in that packet.

No additional defect, smell or nitpick is established in this pass. Source/borrow/type/layout, old first errors, current/raw/refusal/held/reopen/copy/peak and all affected exporter/Native/binding tests remain unperformed on this candidate. Existing B2/B3/B4, Simple/Q399, Source/provider/formal and final integrated gates remain required. Those acknowledged proof obligations are not extra findings.
