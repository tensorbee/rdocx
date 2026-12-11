# F-X374 successive style material pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Independent bounded test-material assessment of Q1502-STYLE-MATERIAL1. All eight payloads authenticate against manifest SHA-256 `f4dae3d2dad806e7d39d908c8d6ad51469822f9f6d16decabeedbb93099f2990`, including handover `2d33f1af096c13916880de0b8c423d0b0a31d119a47f1091fbfa56881df5d550`. I did not author this material. No candidate application, compilation or execution occurred.

The fixed Merge1 then Merge2 expectations follow the actual allocator, rather than observed output or a production-policy change. Its lookup is the donor's original style ID. Its used set includes existing destination IDs, so the second unequal donor collision cannot reuse the already occupied Merge1 alias. The three original source IDs remain opaque style identities. See `crates/rdocx/src/field.rs:10700` and `.claude/plans/F-X374-design.md:347`.

The Native diff is confined to f374_styles. Its input definitions independently fix paragraph/character/table types, names, red donor versus blue destination values and the paragraph's OnlySource base. Actual imported direct paragraph and adjacent table roles are selected structurally, with explicit run and table references. Each import checks its exact ordinal and copied definition before and after reopening. Append modes retain original IDs, blue destination definitions and no Merge1 alias. Existing defaults, direct formatting, distinct list instances, donor preservation and output roles remain. See `.claude/scratch/F-X374-product1-20261129/Q1502-STYLE-MATERIAL1/document.tests-only.rs:62690`, `.claude/scratch/F-X374-product1-20261129/Q1502-STYLE-MATERIAL1/document.tests-only.rs:62766` and `.claude/scratch/F-X374-product1-20261129/Q1502-STYLE-MATERIAL1/document.tests-only.rs:62840`.

The Python C8-I graph checks both imported paragraph/table pairs at fixed slots 2/3 and 4/5, all six exact copied definitions and the original host styles. These assertions apply to actual installed saved/reopened outputs and the Native comparand. Existing held styles, donor/held handles, stale receiver behavior, list/default predicates and other roles are retained. No last-table-cell or global last-reference search supplies the style oracle. See `.claude/scratch/F-X374-product1-20261129/Q1502-STYLE-MATERIAL1/test_core.proposed.py:27987` and `.claude/scratch/F-X374-product1-20261129/Q1502-STYLE-MATERIAL1/test_core.proposed.py:28070`.

This closes only the bounded source/material assessment. The full test-only document image retains Source3 production and must not overwrite the separate active product implementation. Apply the owned function and Python delta only through the later reviewed combination. Tests remain uncompiled and unrun, with no OLD/FIXED, installed, LOCAL or final-gate credit. See `.claude/scratch/F-X374-product1-20261129/Q1502-STYLE-MATERIAL1/HANDOVER.md:3` and `.claude/scratch/F-X374-product1-20261129/Q1502-STYLE-MATERIAL1/HANDOVER.md:9`.

END.
