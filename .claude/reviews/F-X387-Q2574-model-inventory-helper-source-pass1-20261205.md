# F387 Q2574 model inventory helper source pass1

Defects: 0. Smells: 0. Nitpicks: 1.

Independent bounded review of the ended helper-only source epoch. Read HANDOVER first and authenticated all39 local manifest members, manifest SHA825c81fa6e8e350a53acb19fb50dd4776fffd97624bb3e4dddabaed474bd82f2. Actual normal Text3364233/5303b17fb4299a65d286371a0d3486378f29b991a697b48b6e1c34b7ea078fd9 agrees across text.AFTER, SOURCE and SOURCE-END. Only this report was written. No source, scratch, progress, state, runtime, target or F358 restoration action occurred.

## N1. Preservation record carries stale before/after hashes

`.claude/scratch/F-X387-Q2574-MODEL-INVENTORY-HELPER1-20261205/PRESERVATION.json:2` declares after_sha2567e69ec87, while the actual authenticated text.AFTER.rs and SOURCE Text are5303b17f. The same record at `:5` declares before_sha256ef6371ee, while the actual authenticated text.BEFORE.rs is9884850f7d9c76385cc70808d922602ad7de1ce09caaa945481a43294ad95a82. These documentary fields do not identify the sealed whole images. Preserve the original record and supply a correctly pinned operative supplement. No source correction is implied. The manifest and actual whole files remain independently usable for this assessment.

## Actual helper and unchanged contract

The helper changes only its actual model inventory at frozen `text.AFTER.rs:74711`. Ordered owners start with the parent's direct instruction fields, then walk the real stored paragraph. Encountering WordOwner::Field appends that direct root and stops rather than recursively counting its own nested children. This retains the old direct-root meaning of all_nested_fields_in_source_order. Flat owners still call the unchanged getter at `:74749`.

The Control branch at `:74719` uses actual content boundaries and positioned revision owners, then the actual Paragraph/Table/Row/Cell/Run/nested-Control variants. RawXml stays opaque. It deliberately excludes original_resource_runs backup storage. The existing generic resource walker would include those backups at `SOURCE/crates/rdocx-oxml/src/document.rs:1660`, so the local substantive branch is necessary for this model inventory rather than a new production traversal rule. CT_Sdt's actual content/revision fields are at `SOURCE/crates/rdocx-oxml/src/content_control.rs:1305`.

Other owners use the existing concrete WordOwner resource_children implementation at frozen Document `:1615`. Revision access is borrowed through its existing content/content_paragraph/nested_revisions getters at `SOURCE/crates/rdocx-oxml/src/revision.rs:980`, `:986` and `:1041`. No mutating physical/accepted getter or context clearing is called. The pending-stack reverse extension preserves each yielded concrete child sequence for the bounded existing helper callers. This assessment does not claim a new universal physical-order public inventory contract from the resource walker.

No XML read, tape reconstruction, constructor creation, producer/source reassignment or strong source hold is added. Actual expected count and constructor-slot assertions still consume the independently parsed model and independently produced tape at frozen Text `:74751` onward. Real source-piece coverage, holder, context, overflow and negative checks remain. The changed helper does not fabricate producer observations or make an unavailable Source claim healthy.

Independent complete-function comparison confirms all33 selected Text whole-case bodies are byteexact. Replacing only the helper reconstructs the complete before/after Text. The other six selected cases retain their unchanged-consumer source basis. Whole-module equality is correctly not claimed because the shared helper intentionally changes. Production and accepted-view getter at `text.AFTER.rs:15758` remain unchanged.

Current correction is UNCOMPILED/UNRUN. Prior failed feedback remains failed history. Actual B ownership partition, scanner completeness, all39 runtime feedback and provider/final obligations remain separate. No new runtime, Source or full-A/Native-B acceptance is awarded. Review ENDED.
