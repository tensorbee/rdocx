# F-X380, Python preparation affected protocol, pass 2

**Reviewed**: Frozen prep3, affected Q1399/Q1400 corrections to prep2's Native data-only driver and corresponding derivation/protocol. This is not an installed LOCAL or strict identity-oracle approval.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Authentication and independence

All14 payloads authenticate against `.claude/scratch/F-X380-python-local-prep3-20261129/MANIFEST.json`, SHA-256 `e13554cecb7b6f4ae30672a500500d7dc8d3acf62fd7f9dee0987094ea22311a`. HANDOVER hash is `0ba74d2bdcfaf0cdeeb277c877d5e8726eb50b61e05452ad1a704150793eac8d`. Candidate hash is `bda9001836dbbcb1133dadd41570f8cd99fbdba26f40db80fb5b9fd0046440b9`.

All API pins authenticate, allowing later canonical-plan appends. AFFECTED.diff and INVERSE.diff reconstruct exactly from complete before/after images. Removing the single exact NATIVE-ADDED.rs insertion restores full phase8 document `a74bf294`. Existing carrier code and the earlier protocol/evidence packets are retained. A different agent authored the remediation. I did not edit this candidate.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

## Q1399 closure

The candidate now snapshots the actual candidate receiver immediately before candidate.import_fragment, including package parts, serialized OPC bytes, model backing and identifier/style/optional numbering Arcs. Every Err compares that same receiver to those snapshots before exact-cause classification. Existing separate host and donor preservation checks remain. See `.claude/scratch/F-X380-python-local-prep3-20261129/document.candidate.rs:67755`.

These operands are accessible in the existing document tests module. The model comparison uses the actual dereferenced backing, rather than an inaccessible private field or equality substituted for identity. Existing f378_package_bytes takes an immutable package and serializes into a fresh local buffer at `:61669`. It does not prepare or mutate the candidate. This is the correct transaction boundary: import_fragment itself stages from its receiver before fallible work at `:43023`. The separate outer host cannot hide candidate mutation from the new assertions. Prior pass1 D1 is closed in source, without claiming an observed refusal pass.

## Q1400 closure

The positive host and donor now require parsed docDefaults=None and qualified input main XML ASCII/HAnsi/size attribute inventories empty before the import at document.candidate.rs:67718. Both saved and reopened output main parts require the same qualified inventories empty at `:67820`. Existing f378_attributes validates the Word expanded element namespace and requested expanded attribute namespace at `:61675`, so foreign same-local attributes do not masquerade as these values.

I independently checked all eight STATIC-DEFAULT-INPUTS records against their pinned synthetic package hashes and actual styles/main ZIP XML members. Their stated absent-default facts match. These are static input facts, not product-parser execution. The candidate contains the actual future runtime assertions, and DERIVATION.md:11 now describes them accurately. Prior pass1 D2 is closed in source.

The real for_insert_document policy and preserve_source_effective_defaults path remain unchanged. These cases exercise absent defaults only. They supply no fallback-font oracle, nonempty-default materialization proof or waiver of source-effective-formatting behavior.

## Readiness and applicability

Unchanged prep2 caller/operand/policy, input70 provenance, six General options, three exact refusals, guarded fresh output files and first-unexpected stop protocol remain applicable. The public Python insertion chain still uses the real General import, not Rust's body-only method or a private Source substitute. No linked Q1401 work or unfrozen worker change was examined.

The corrected candidate is source-ready for Root to consider its finite Native input/data-qualification application and execution grant. It remains DATA_ONLY_NOT_LOCAL_GREEN. Unresolved full parsed C-EQUIV style equality, serialized numeric equivalence and final physical owner/relationship identity predicates remain explicit. They need independent source-backed reconciliation and a frozen strict expected image before matching Native/installed acceptance. Observed output must not mint that oracle, and data-only body0 cannot later be reclassified as LOCAL.

Actual successor source/config guards, build/artifact, positive exact catalogue and body are unperformed. Installed interpreter, wheel, extension/RECORD/shadowing proof, Python carrier and focused test remain unobserved. Original Source/Bytes/rich/formatter obligations, sensitivities/restoration, scoped checks, full working microscope, integration, genuine LOCAL and final riders remain. No Cargo, Native, Python product execution, installation or other runtime action occurred during review. Only this report is written. Review ends here.
