# F-X380 Q1455 affected test source pass 1

## Scope and independence

Independent narrow review of f359's ended mechanical correction after actual OLD compilation reported E0609. This agent authored prior material preflight1639, which missed this member typo, and did not author the correction. Only this review is written. No source, Cargo, catalogue, body or runtime action occurred. Prior unaffected material/source assessment remains applicable, without repeating it as a fresh full microscope.

Authenticated HANDOVER0513092d86243fb4743a9b148eba70642386185cec0be4482b710df35cfe6f61, manifest641f8a4b46dddbe88e710702bebc48dfc795f58ba69aa101c4977f591560bd13 and all17 members. Reauthenticated all35 original remedy and15 original applied-OLD payloads. These epochs remain unchanged.

## Defects: 0

None in this affected scope.

## Smells: 0

None in this affected scope.

## Nitpicks: 0

None in this affected scope.

## Exact correction

`.claude/scratch/F-X380-Q1455-test-property-fix1-20261129/OWNED.diff:3` changes only note.paragraphs[0].ppr to note.paragraphs[0].properties in the new delta-note assertion at document68605. The actual declaration is `crates/rdocx-oxml/src/text.rs:17633`, where CT_P has properties:Option<CT_PPr>. Its former ppr access does not name an existing field.

Independently checked the entire before/after byte equation and exact inverse. Everything outside that one member token is unchanged, including as_ref/unwrap, num_id and fixed Some(1). Full document after, OLD-proposed and FIXED-proposed images are identical at125199aced896ac0c8c83a5a1e4fbd6202fec3153e3a9d7bcebe8e82d090f0f5. The complete previous c58ca107 beforeimage matches the original remedy image.

Every ACTUAL-OLD7188/355/24/30 map has the exact previous applied-OLD membership and hashes, with document.rs as the only changed entry in the source-bearing maps and all30 configuration entries unchanged. The identical corrected document overlays the prior FIXED prospective maps, again without another changed input. Field OLD89e0, proposed production, template, Python, old/new test bodies and independent expected graph remain exact. FIXED production has not been applied by this correction.

The canonical Q1455 adoption at `.claude/plans/F-X380-design.md:1262` preserves the failed compiler epoch and explicitly records no catalogue/body or semantic RED. This review does not reinterpret compiler failure as a test result, claim a successful typecheck or alter those records. A fresh authorized OLD build and positive catalogue must still precede the intended bodies.

## Disposition

The exact one-member test correction reaches0 defects,0 smells and0 nitpicks. Root may separately grant the missing OLD build and qualification phases using the corrected actual maps. No full microscope, runtime RED/GREEN, production application, binding/LOCAL or final credit follows. END.
