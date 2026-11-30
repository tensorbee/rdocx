# F-X387, Q1618 applied diagnostic source review pass 1

Result: 1 defect, 0 smells, 0 nitpicks. This independent review assesses the frozen affected source and its actual predecessor evidence. No current compiler or behavioral result is inferred from source inspection.

## Defects

### D1, new retained-run diagnostics are appended after child diagnostics

`crates/rdocx/src/comparison.rs:28871`

In compare_complex_paragraph, the existing successful publication closure appends run_diagnostics at28839 and then control_diagnostics at28840. The new retained-policy loop runs only after that closure returns and appends its source-residual diagnostic directly to the final diagnostics vector at28872. A proved opaque-only direct run therefore reports after child-control diagnostics already emitted by the same paragraph. It can also report after a later direct run's existing diagnostic.

The approved contract explicitly requires paragraph, run order, then child-control order at `.claude/plans/F-X387-design.md:58`. This new path violates that order for a cached-result paragraph containing a direct retained opaque-only run and a diagnostic-producing inline control, or a later diagnostic-producing direct run. The source proof is available to this fallback through record_field_run_policy's current frame, so the missing typed root attribute does not prevent the new warning from reaching this late append.

Keep the same actual proof and old fallible publication prefix, but stage the newly earned run warning into its ordered run position before the already staged child diagnostics are published. Do not replay child comparison or checked reads. Add a mixed-owner ordering control with exact diagnostic locations. The new four-cell single-result-run control at40824 establishes presence and deduplication expectations but cannot detect this ordering defect. This is a source-established contract failure, not an executed reproduction.

All production citations above refer to `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x387-codex`.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Source authentication and cause

The29-member source manifest independently hashes to `a31a6f5398dd1d99e741f2775277b44b014efadab52c45067b4a6d761a336810`. All29 payload sizes and hashes match. Current comparison.rs is `bbc558ed3d7039ea1ea4abdd49c78b5fc778e126b697e568140944fcfecc1dd3`, matching its actual saved afterimage. Both7109-member inventories were inspected. Exactly comparison.rs changes, and all7109 current worker files match the after inventory. The one-file169-addition/19-removal patch leaves lower text, configuration and other carried product sources unchanged.

The actual old opaque test fails at its diagnostic assertion after public compare returns Ok. The legacy unmodeled_run_properties_differ predicate at36305 only compares language_extra_attributes, revision_xml and revision_xml_positions. It cannot observe a general unknown rPr root attribute absent from the typed model. The existing strict residual classifier retains that qualified source fact. The repair correctly consumes those existing paired residual vectors after the actual role, address, current-frame origin, selection and Input checks. It adds no parser, source lookup, public getter, Source role or publication permission.

The private return value is only positive after the original paired policy attempt succeeds. Failed association or proof retains the existing truncate/index rollback and pending-policy path and returns false. Original residuals remain compared against actual edited residuals before original-biased publication. The patch does not change preserve_run_source, property composition, prior-property ownership, reader/writer Results or final publication.

## Caller and work assessment

All five actual record_field_run_policy callers consume the returned decision. The two OriginalCurrent fallbacks avoid duplicating an existing typed-property warning. The direct compared_run_xml path captures the diagnostic length around its nonrecursive implementation and adds the residual warning only if that implementation emitted none. The paired wrapper retains its original legacy diagnostic predicate. Its projected no-op branch is inside ignore_formatting handling, and the new decision returns false in that mode. Ignore-fields and unavailable paired policy remain inactive as before. Word/Character grouping and selected raw/typed ranges are unchanged.

The decision borrows existing residual vectors. It introduces no shipping residual allocation or extra source walk. Private counters count two actual owner lookups and the actual residual length check, then only reached entry equalities. Differing lengths short-circuit entry work. The byte counter measures the combined lengths of strings supplied to reached comparisons, rather than claiming CPU byte visits, parse work or retained storage. Checked accumulation invalidates only measurement on overflow. Two valid String lengths also fit their intermediate usize sum because each allocation is bounded by isize::MAX. No new product Result or old-error priority comes from observation.

The four new fixed public cells distinguish unchanged input, supported modeled-only change with identical opaque facts, opaque-only change and simultaneous opaque/modeled change. Their exact old-message and single-warning expectations reject unconditional diagnostics and an always-false handoff. They do not replace original current/prior-property, ignore, granularity or complete lifecycle controls. D1 is the remaining ordering gap.

The actual patch does not edit the original7010-byte opaque body, the ten requested predecessor bodies, old probe IDs/messages or old numeric schema. The source preservation record and the full affected diff retain those oracles. No old failure is recast as success and no original output assertion is removed.

## Actual predecessor qualification and remaining debt

The231-member actual execution manifest independently hashes to `0b0d01775d517d12b86089d5968c14e764e2e6171100e6f6ba419c92bee4672f`. All231 payload sizes and hashes match, including retained copied binaries. The actual rdocx artifact is236975816 bytes with SHA-256 `e7a99e71616110a45c669965cca4c18bb884969f24f683565fec14ce7e6cfe48`. The lower artifact is63848680 bytes with SHA-256 `d3df8c455f448ef751dd4af47d0e5f0dae8016e8af539c9dddfe0c63792dd58b`. Their captured Cargo records identify the actual worker manifests, lib/test profiles, features and fresh=false artifacts. No artifact was executed during review.

Actual receipts show20 ended children,19 with exit0 and BODY8 with exit101. Both version probes, CHECK, BUILD, catalogues1 through8 and bodies1 through7 qualify under their source/config/tool guards. The first seven body streams contain their actual passing footers. BODY8 stderr records `assertion failed: !diagnostics.is_empty()` at old comparison.rs41541. Its earlier private controls and public compare Ok precede that unchanged assertion. Diagnostic-content checks, save/reopen, Accept and output checks follow it and were unvisited. BODY9 and BODY10 were not run. The outer process was actually waited to exit1.

That evidence qualifies the recorded predecessor frontier and applicable earlier controls, not the new source. No opaque output loss is established. The new four-cell body, original opaque successor, two upper work bodies and new compiler/artifact/catalogue/body capture remain unperformed. Full Native acceptance, the original additional11 bodies, sensitivities, full working/scoped review, installed consumers and all original Word/schema, hash49, Source/resource, SemVer/package and CI gates remain due. This review does not grant full LOCAL or provider completion.

Review ended without remediation or any non-review file change.
