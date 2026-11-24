# F-X376 started property fixture contract pass 1

Bounded source, approved-contract and recorded fixture assessment. No execution or code changes performed.

## Confirmed discrepancy

The literal Started jc case is not equal-typed to Empty jc. The lower Start dispatch handles rPr, numPr, borders, tabs, section/change and toggles, but has no jc assignment. Its final arm retains the complete element in revision_xml. See `crates/rdocx-oxml/src/paragraph_properties.rs:831` and `:940`. The Empty arm assigns jc at `:991`. The existing ordinary typed guard reconstructs only permitted fields and compares the complete value, so a retained revision_xml entry is outside that finite domain. See canonical `crates/rdocx/src/table.rs:903` and `:1010`.

The new fixture instead marks Started jc as both removable and equal-typed at worker `crates/rdocx/src/table.rs:6095`. The actual expanded run fails that equality premise before merge at `table.rs:6164`, as recorded in worker `.claude/scratch/F-X376-context-completion-runtime1-20261124/native.log:1563`. The packet reports CHECK0 and two passing aggregates, with this third aggregate failing and later loop rows unexecuted. This is a fixture qualification failure, not a new semantic RED or evidence that production must consume this retained capsule.

There is also an unshipped wording overclaim. `.claude/plans/F-X376-design.md:245` promises removal for the listed clean source forms, while `:256` accepts Start and Empty under the same source grammar, without explicitly separating source acceptance from current typed eligibility for this actual projection. T10 at `:376` similarly calls a single clean finite owner positive. Read literally for Started jc, those statements exceed the binding unchanged typed-gate conjunction at `:262`. They require explicit amendment rather than silently narrowing a test.

## Supported same-policy correction

Keep literal Started jc as a retention case on every selected source layer. Assert its actual jc None and retained raw jc capsule before merge, instead of equality to Empty jc. Retain full paragraph/source identity after merge and reopen. Do not change the lower parser, finite helper or admission policy.

Add genuine Empty and Start/End pPr-root positives with default typed properties on each selected layer. Keep clean Empty-jc right-alignment positives and their genuinely equal-typed opaque-root and opaque-child pairs for defaults, paragraph/base, table/base and conditional owners. Keep duplicates, aliases, current edits, clear-with-retained-source, numbering and all existing mandatory cases. This retains the complete A8/T9 discriminator rather than replacing it with authored no-source examples.

Separately require the source-only token checker to accept the empty-payload Started-jc form with its actual qualified value. That proves the promised Start/Empty source grammar. The full merge conjunction must still reject its current nonfinite typed projection. Existing production checks already apply both gates to style, conditional and defaults owners at worker `table.rs:1319`, `:1330` and `:1379`.

Amend the sole plan precisely: the finite source grammar accepts both event spellings, but removal additionally requires the actual current typed finite guard. A source-ordinary form whose existing parser retains a revision_xml capsule is a retention case. T10's positive means a single source-ordinary owner with a qualifying current typed projection. Preserve explicit clean namespace-only pPr-root positives in both event forms, Empty-jc and combined supported positives, and all A8/T9 equal-typed opacity pairs. This corrects an unshipped projection assumption without relaxing the source checker or weakening the unchanged typed gate.

## Limits

Product defects identified here: 0. Contract/fixture qualification discrepancy: 1, cited above. Structural smells: 0. Nitpicks: 0.

The proposed corrected cases remain uncompiled and unexecuted at this review boundary. All three aggregates, remaining imported layers, constructors, installed owners, meaningful mutants, microscope and genuine LOCAL provider gate remain due. No F379 dependency completion or final acceptance follows this assessment.
