# F-X355 work and staging facts review, pass 1

## Counts and disposition

Defects: 0. Smells: 0. Nitpicks: 0.

The supplemental note accurately distinguishes the existing census guard from cumulative Field accounting and identifies the remaining staging choices. Accept it as factual design input only. It supplies no accounting waiver, funding result, approved API or source readiness. F355 remains draft with B1/B2 open.

Reviewed the complete markdown_field_fix-authored `.claude/scratch/F-X355-current-design-20261120/WORK-CENSUS-STAGING-FACTS.md`, independently authenticated SHA256 `b2d479672f678c44edacac307c19c4373910ceffa439935be5e08a33571a94ab`. Current Native document `6ba15d67`, lower document `3863ab1f` and lower text `77b779b1` hashes match the cited source epoch. My original F355 investigation is outside this independent assessment.

## Verified facts

The census equality follows from the actual expressions. With K equal to W_NS.len() + 64, each zero-current, zero-raw binding guard contributes K times its prefix/URI lengths. Summing ancestor and root contributions and adding retained item bytes gives the same K*S + R computed by retained_source_envelope. Checked arithmetic and its original errors remain substantive. These local variables do not persist or update emitted/copy counters. See `crates/rdocx-oxml/src/text.rs:30269`, `:30287`, `:30309` and `crates/rdocx-oxml/src/document.rs:14656`. The note correctly refines the prior wording instead of claiming that recomputation demonstrably renews a ledger at `.claude/scratch/F-X355-current-design-20261120/WORK-CENSUS-STAGING-FACTS.md:9`.

The retained paragraph byte count covers selected raw records, not all typed text, properties or generated output. It cannot silently become a universal paragraph-output budget. Persistent Field membership, constructor/output allowances and sticky state are different real mechanisms. register_model_fields deduplicates actual initial membership and adds its derived allowance, while reserve_source_publication_copy performs real cumulative reservations. See `crates/rdocx-oxml/src/text.rs:19908`, `:3057`, `:3903`, `:3958` and `:4152`.

The sink distinction is also accurate. model_source_output sets field_only, and NormalizedWordOutput charges according to actual new-Field, retained/prepaid and final-writer transport state. Current ordinary outer paragraph emission uses Vec and no outer FieldXmlEmission. Globally enabling that emission or charging every sink byte would change refusal policy rather than merely retain a session. See `crates/rdocx-oxml/src/text.rs:3740`, `:4322`, `:22327` and `:22364`. Scoped repeat_source reserves positively observed Field publication demand through its actual copy path, which does not prove that every scope/vector/non-Field allocation is cumulatively charged. See `crates/rdocx-oxml/src/document.rs:8410` and `crates/rdocx/src/document.rs:11839`.

The identified ordinary allocation sites exist: ancestor frame cloning/Rc installation, paragraph root/context construction, ordinary replay copying, staged model cache cloning and block assembly. Carrying their original census values would preserve facts but would not create missing debit enforcement. See `crates/rdocx-oxml/src/text.rs:457`, `:472`, `:22364` and `crates/rdocx/src/document.rs:4720`, `:11751`, `:11759`, `:11839`. The note explicitly leaves any new accounting rule unselected at `.claude/scratch/F-X355-current-design-20261120/WORK-CENSUS-STAGING-FACTS.md:36`.

## Staging and remaining decisions

The ordinary lifetime argument is coherent as proposed staging. A begin operation that really completes the unchanged conservative writer rules out that writer's reached errors before a session is returned. Immutable borrowed inputs then allow later declaration errors to follow that successful pass. Actual Field work must be retained from that first pass, and final scope or cumulative demand may still cause a new failure. The note claims feasibility, not implemented validation or guaranteed funding. See `.claude/scratch/F-X355-current-design-20261120/WORK-CENSUS-STAGING-FACTS.md:40`, `:42`, and the current fresh-work construction at `crates/rdocx-oxml/src/text.rs:22327`.

The scoped distinction is valid. The unapproved final signatures carry no successful prior conservative-emission relation. check_source proves operation identity, and successful returned-read facts prove input correspondence, not an earlier emission of the same unchanged current owner. Native can establish its own borrowed-owner sequence, but that cannot silently become a promise for arbitrary public callers. An additional substantive conservative pass would need its actual work accounted for. See `crates/rdocx-oxml/src/document.rs:6806`, `:6965`, `:7628` and `.claude/scratch/F-X355-current-design-20261120/WORK-CENSUS-STAGING-FACTS.md:44`, `:46`.

Before source selection, explicitly resolve the ordinary non-Field accounting domain, the scoped single-call versus producer-protocol error promise, and actual unchanged-envelope funding. None is waived by this clean factual review. No new allowance, receipt, public method, Source ingress or admitted-input exclusion is selected. Actual representative predecessor/fixed proof, owner correspondence, counter observations, atomic installation/refusal, compatibility and final gates remain pending. These stops are explicit at `.claude/scratch/F-X355-current-design-20261120/WORK-CENSUS-STAGING-FACTS.md:50`, `:51`, `:52`, `:58` and `:60`.

Only this report was written. No source, compiler or runtime action occurred. Review ended without remediation.
