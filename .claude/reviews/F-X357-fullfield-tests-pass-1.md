# F357 full-field test cohort pass 1

Defects: 1, Q1262 raw-descendant oracle gap. Smells: 0. Nitpicks: 0. No new production defect is inferred. Known Q1260 is separately adopted and not duplicated here.

Authenticated all ten immutable source members against manifest `acf4c9b420a992e9fe83f7a05ad9dcf751e877c18b89c05e39dd914d5b70a14d`. Full styles after-image is `ed261d6482eef5ed85f1f3de7d2fa4e766bb6870a05c8c11c1eb3e3bf7b7f803`. Its entire preceding source/test bytes match Native24 source8ee0331d, with eight new bodies and concrete local helpers appended before the existing module close. Source citations below refer to this immutable styles.rs.after, not an evolving worker image. No source, plan, scratch, Git, Rust, target, executable, UI or probe operation occurred.

## D1, Q1262: raw-wrapper nonownership does not test descendant exclusion

The common full-field helper decides ownership by matching only the configured owner_local against the lexical local name of recorded root bytes (`crates/rdocx-oxml/src/styles.rs:12702`, `styles.rs:12716`). For raw/revision rows, expected=false therefore checks only absence of the opaque/revision wrapper's own local name. Concrete revision_xml input contains `<x:opaque ...><w:b/></x:opaque>` (`styles.rs:13407`). The rPrChange input contains real Word rPr and b descendants (`styles.rs:13396`).

An incorrectly recorded known Word descendant inside those unowned spans can leave the tested wrapper owner absent, preserve all ordinary bytes and parent containment, and still pass owned==false. Complete-unit qualification does not close that test gap: an unmatched reader ownership row returns Ok(false), not Err (`styles.rs:678`). The helper ignores unit=false whenever expected=false (`styles.rs:12739`). Thus the code can print a successful nonowner row without asserting that its raw subtree remained free of ownership roots.

The approved inventory explicitly preserves raw/revision transport without descending its XML to mint ownership (`.claude/plans/F-X357-design.md:1431`). Add a direct namespace-qualified physical-span exclusion for every ownership root contained in an actual raw/revision subtree, including known Word descendants. Preserve independently eligible enclosing property roots and typed-root attribute carriers. Do not replace those legitimate conditional dispositions with a blanket all-roots-empty rule or a fabricated all-positive expectation. Keep literal-byte custody and actual typed/raw premises. This is a discriminator gap in the new test cohort, not proof that current production minted such a root.

## Literal field and context coverage

The five literal field rosters contain59 RPr,57 PPr,20 TblPr,17 TrPr and12 TcPr entries, each with unique field names asserted by its body. The first three run selected and canonical contexts, while row/cell use their real canonical routes, yielding301 authored contexts. Expected ownership is independently written per case, not copied from planner output. It represents267 positive and34 nonowner contexts, not301 admitted semantic owners.

Each case first asserts the actual existing parsed value or raw carrier. Canonical mode selects real existing public cache/model paths rather than creating a proof model. Ordinary Style bytes must match the selected publication unit. Positive owner cases also require complete actual unit qualification, whose shared reader checks actual physical role and parent identity. Consequently the helper's local-name check is not the only positive gate. Root containment is separately asserted. Extra attributes sharing font/color/language roots and actual current numeric raw carriers are not mislabeled as independent XML owners.

Raw/revision/position/derived rows remain explicitly distinct: twenty table fields include seventeen semantic fields and three raw-authoritative members, moved_away is a derived row-selection fact without an emitter, and numPr opaque content can retain an independently eligible container. These authored dispositions align with the approved conditional-root inventory. D1 concerns the missing negative assertion inside their unowned physical regions, not those legitimate dispositions.

## Nested values and caller controls

The23 nested types use concrete existing model values, primarily parsed from one real styles input. Each optional-member control requires an actual non-None premise and independently changes the member before asserting the real projection differs. Nonoptional values have explicit changed counterparts. Tabs exercise actual order and cardinality, columns actual order, and section references actual order/cardinality contrasts. HdrFtrRef values are explicitly publicly authored for the projection controls, with the separate Q1218 reader-context limitation disclosed. They are not presented as imported reference admission. These are lower projection sensitivity tests, not23 complete public publication lifecycles or invented Native observations.

The shared-color control uses real main, default, conditional and paragraph-mark callers, with independently required actual color/tint/shade values and the final shade-only physical owner. It requires ordinary byte parity, parent containment and complete actual unit qualification. It is designed to distinguish the already-known Q1260 shared LAST-assignment defect, not a new field-test finding.

The partial-group control supplies real fonts, language, spacing and indent sequences in both main and defaults, for eight authored contexts. It requires combined typed values, exactly one successful LAST owner matching the independent second assignment, no later unassigned or foreign peer owner, literal opaque entity custody, ordinary parity and complete unit qualification. Expected source winners are literal inputs, not values obtained from the planner.

## Execution and review boundary

This is source/oracle review only. Native25 is running under separate ownership, and no actual completion or field/type count is inferred from arrays, labels or requested commands. Any compiler/setup failure, partial ledger or actual hook mismatch must remain its own reached frontier. No old test has been rewritten or promoted to this unqualified cohort's runtime artifact.

The complete old source/applicability chain through Native24 is preserved. The new test cohort does not by itself close final full165/23 qualification, Q1260 implementation, B1 omission, Native real consumers, meaningful fault campaigns, HLD completion, full working microscope, scoped or final Word/installed/SDK/CLI/WASM/hash/resource/CI/SemVer gates. Q1262 must be corrected and actually qualified before claiming this negative test boundary is complete. Only this report was written.

END. Review-only lease released.
