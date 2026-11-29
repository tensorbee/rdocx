# F-X380, Q1403 part identity and Q1404 provenance, pass 1

**Reviewed**: Frozen generated-path fixture successor and separate Root provenance correction. This is affected source preflight only.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Authentication

All11 payloads authenticate against `.claude/scratch/F-X380-Q1403-part-identity-candidate1-20261129/MANIFEST.json`, SHA-256 `9488d476c547a00fd6e8d18d5562ff3087bc3cffac40de16395111673e752d67`. HANDOVER hash is `c96052b4372b2d0219c926cf75cb68e042ab1218aa332d5474180266cff91715`. Full candidate is `5cbb5c52e61184edd57d3980850e0441ac2af4f22a978dc8e916b284ff9f5aeb`.

API pins authenticate, allowing later canonical-plan appends. Forward and inverse reconstruct exactly against linked beforeimage `d8d389e1`. Only the linked function changes. Factory, error function, all preceding code and whole phase8 prefix remain byte-exact. The7188-entry proposed map changes only template relative to its recorded current map. These are authenticated candidate/readback records, not a new live-source claim.

## Defects

None found. Q1403's path-oracle defect is corrected in source, with later actual coverage still pending.

## Smells

None found.

## Nitpicks

None found.

## Exact path derivation and affected composition

The frozen allocator at `.claude/scratch/F-X380-product1-20261129/document.rs.controls10:7782` first tries the complete preferred path, then splits at the final dot and appends -merge-N to the full stem. Occupancy uses canonical identity, while returned stem/extension spelling is preserved. It does not choose the next header family ordinal.

The real importer supplies the selected relationship's resolved source path and uses this allocator for fresh copies. copy_fragment_part keeps that selected destination at frozen field.rs.controls10:12630. OPC set_part uses an existing case-equivalent physical key if present and otherwise inserts the supplied spelling at `crates/oxml-opc/src/package.rs:1197`. Path normalization at `:2562` preserves letter case. The image-only canonicalizer at frozen document.rs.controls10:31845 does not rename these H/F parts into header2/header3.

Accordingly the first occupied header1 stem yields `/word/header1-merge-1.xml`. The intentional alias changes the resolved wire to `/word/HEADER1-MERGE-1.XML`, retaining the actual first-produced Arc and canonical private cache association. A subsequent copy from that occupied preferred wire yields `/word/HEADER1-MERGE-1-merge-1.XML`. The candidate updates current-Arc/source lookups, original-lineage rejection, exact factory wire expectation and later fresh-owner style/reference assertions coherently. See candidate FORWARD.diff:3 onward. The existing final target vector explicitly lowercases resolved targets, so its expected second nested identity is correctly lowercase there. No generic any-target oracle replaces the literal graph.

Initial absence predicates constrain these fresh identities before the operation. Old-user bytes, first-produced Arc preservation, MailMerge names/REFs, HeaderOnlyMerge1 and actual work assertions remain. Pass0 registration-only and pass1/pass2 nonempty recipe requirements are unchanged. The candidate does not change Source ownership, production behavior or counter interpretation.

The independent all-empty input and real late-comment publisher input each start from their own occupied header1 with no first-merge target. Both now use the same correct first fresh path. The all-empty raw/own-relationship/target payload and zero-production assertions remain. The cache-hit input preserves initial reuse, comment0 to1, had_completed=false fresh fork, actual scalar publisher, hit1/no replay and exact old/fresh saved graph. These earlier coverage assessments remain applicable except for the corrected source-derived path literals.

The separate factory's explicitly authored Header2/mixed-case members are untouched. The full first-error body and document DATA_ONLY driver `bda90018` are also unchanged. No observed DATA output is used as the path oracle.

## Q1404 provenance confirmation

The Root-only correction `.claude/scratch/F-X380-combined-provenance-correction1-20261129.json` authenticates as `d8a85c618922037b6a0f4be620c3f4e11bcd1ef2614b57033dd645dcd97c6498`. Its referenced original applied manifest remains exactly `96629c1f259ea767a4741f5fc5c9b7d595ca1662c6d941833cf5e0b04d205245`, and ADOPTION.json retains the recorded original payload hash. The false original actor string is preserved historically rather than rewritten.

I confirm my own role was independent reviewer only for prep3 `bda90018` and linked `d8d389e1`. I authored or applied neither candidate. The correction records f401 as candidate author on explicit Root-received confirmation and Root as exact applicator, consistent with the assigned authorship and review handovers. My reports `a7ba867a` and `57e172ca` remain independent reviews. This provenance correction changes no source, runtime result or review judgment.

## Readiness and limits

This candidate is source-ready for Root's separate application/artifact/catalogue/body decision. Pass2, final linked graph, independent all-empty and real-publisher cache-hit assertions were unvisited after the prior Q1403 failure. The correction supplies no actual GREEN for them and must not relabel earlier source epochs.

Full linked qualification, strict identity reconciliation, matching installed Python LOCAL, sensitivities/restoration, scoped checks, full independent microscope, integration/provider readiness and final riders remain pending. No runtime, worker/source/scratch or status action occurred in this review. Only this report is written. Review ends here.
