# F-X387 root recipe material contract and source pass 1

Result: 1 defect, 0 smells, 0 nitpicks. The selected representation and one proposed registration-counter operand are source-supported, but candidate cost closure is incomplete. No candidate application or execution approval is supplied.

## Scope and authentication

Independent review of canonical Q1457 and the prior late-holder and ingress REV3 contract, against the frozen proposal beforeimage, candidate, exact forward/inverse patch and caller census. Authenticated all10 manifest payloads. Manifest SHA-256 is c1136dbb62caf43c9bd863b8ef200cb5b2ed861a08de1f478548b258094ccba1. The before/candidate hashes are7c9f20b9f55ad2160d4ee9d59dc59d5ca9cb6186be65cd97644849d30939b3ea andc25956498328a875718004024a0f2d4c011fb2735f2639209e4360de92cd2124. Both patch directions were checked in memory. Changing live worker source was not used as authority.

## Defects

D1. New ordered-root holder reads are omitted from actual get-attempt accounting. `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:6492` calls `owner.constructor.get()` in the new ordered-root publication helper. `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:9755` likewise obtains the normalization root descriptor through the new binding. Neither path increments the handoff get counter. The only `work.gets += 1` site in the frozen candidate is the separate comparison-source entry at `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:11482`. Consequently an ordered-root descriptor read, including an empty-holder attempt, performs real synchronization work without appearing in that measurement. This contradicts the explicit real get-attempt accounting at `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/PROPOSAL.md:23` and `.claude/plans/F-X387-design.md:3132`. Instrument the actual added read sites without changing their order, empty-holder behavior, old Results, Source work or numerical allowances. Reconcile actual costs in the affected successor before closing candidate source/cost readiness. This is a source-derived omission, not an observed runtime failure.

## Smells

0.

## Nitpicks

0.

## Bounded conclusions

The two genuine initial captures occur after their actual old successful work and retain the bytes actually copied into ordered roots. Simple capture selects `result_bounds` at `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:15165`. Complex capture clips the actual parent layout by its actual result range at `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:18155`, rather than substituting paragraph coordinates. Completed normalization captures the whole actual completed root after old identity and result registration at `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:9898`. Ordered publication records the actual prefix/root/suffix operands at `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:28287`. A missing operand invalidates observation and supplies Generated coverage, rather than inventing an original source association.

The root token shares the existing holder. It retains no new model, observation, builder or arena. The immutable descriptor takes its completion holder out before final sealing at `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:3421`, and only sets that holder after completion validation at `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:3474`. Existing manual Debug and equality semantics remain outside the new producer operand. This preserves the acyclic ownership design and late old-error frontier. No XML equality, Source map, new registry or Word identity is introduced as authority.

The actual unchanged control constructs two ordered simple Fields through two containing constructors at `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:37249`. Each constructor now allocates one Field binding plus one root binding on its existing holder. Thus the proposed source-derived tuple is exactly arenas2, registrations4, set_attempts2, sets2. Its unchanged assertion still says2,2,2,2 at `.claude/scratch/F-X387-lower-implementation1-20261129/Q1457-ROOT-RECIPE-PROPOSAL1/ROOT-CANDIDATE.rs:37301`. The proposed change affects only registrations in that tuple. It is not a measured result, a budget allowance or permission to alter other expectations. O root tokens, their recipe/layout storage and operations remain additional real costs alongside A/F/C, including the missing reads in D1.

All27 controls, normalization2134, A1-A12, genuine late-error/alias/release controls, old Results and resource/final riders remain mandatory. Unfinished surgical and namespace routes remain explicitly unqualified. No compilation, Native, upper comparison, resource, LOCAL or full-feature credit follows from this review. Only this report was written.

END independent review.
