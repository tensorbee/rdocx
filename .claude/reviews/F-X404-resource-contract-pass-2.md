# F-X404 resource contract, affected pass 2

**Verdict: 1 defect, 0 smells, 0 nitpicks.** The B definition and discriminator close the raw-byte omission identified in pass1. One retained reduction sentence still contradicts that definition. This is the same bounded Q1322 work-contract issue, not a new mechanism or observed resource failure.

Authenticated all five payloads under manifest3db3e25ec1a9a7f3459d6fb80a6aad2ee86027b773ae7c6e5ffe5b0276c63bcc. Handover4c30f701b08efefa27d157de691b340bacb20e420784f81b292bdbccc7ef381b binds proposed plan c8000cd5953f63f584ff3cd1aa349c225ea428dc5b3e7ac29063fc799519852f. Its exact textual successor diff regenerates from the previously reviewed cf5a113f image. Source proposal006591fb remains unchanged. No source, plan, test, evidence or status was changed. Only this review was written.

Citations below refer to worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x404-codex`, with immutable proposal paths explicit.

## D1, retained structural reduction does not condition on B

Citation: `.claude/scratch/F-X404-production1-20261129/RESOURCE-PROPOSAL2-plan.md:105`.

The paragraph now correctly defines additional work as O(E+R*D+L+B+H), with B distinct from metadata and namespace helpers. However, it retains: "With fixed scope width and bounded metadata bytes this reduces to the earlier structural bound". Those conditions do not bound B. The very new fixed-geometry padding control increases B while leaving them satisfied. Thus the complete bound cannot make that reduction on the stated conditions alone.

Delete the reduction sentence, restrict it explicitly to the namespace-helper component, or require bounded actual raw-byte visits as well. No new implementation, measurement, quota or control is needed to correct this single sentence. The source counterexample and recommended B term from pass1 remain unchanged.

## Affected closure otherwise supported

- `.claude/scratch/F-X404-production1-20261129/RESOURCE-PROPOSAL2-plan.md:105` now charges actual byte predicate visits, including multiplicity, declined candidates, zero-length ranges and short-circuit prefixes. It expressly rejects whole-gap-length or constant-per-candidate observations. This is not a tautological reassignment of raw bytes to metadata or preexisting parsing.
- `.claude/scratch/F-X404-production1-20261129/RESOURCE-PROPOSAL2-plan.md:111` fixes paired endpoint tag shape before varying only endpoint interior, paragraph shell or adjacent range gap padding0/8/256. The unchanged actual predicates are at proposed revision.rs1734-1737,1779-1793 and1811-1822. For the selected isolated source-side sites, each successful predicate reaches the n added spaces once. Keeping per-site and per-invocation observations at plan117 prevents the general contract from assuming all gaps are disjoint.
- `.claude/scratch/F-X404-production1-20261129/RESOURCE-PROPOSAL2-plan.md:115` correctly requires nine visits for eight spaces followed by X, then stops before the256 trailing spaces. The failed source side precedes the destination side at proposed revision.rs2057-2065. The proposal conditions the observation on reached earlier premises and expressly excludes installed-pair, downstream semantic or invented public-refusal credit.
- `.claude/scratch/F-X404-production1-20261129/RESOURCE-PROPOSAL2-plan.md:113` retains count4, both public directions, save/reopen, own-shell/neighbors, four endpoint retirements and repeat0. These are future mandatory observations, not authored or executed controls. The A10 row at151 preserves resource acceptance rather than substituting counters for it.

The prior supported scalar, same-endpoint R0 query, E+R+owned-metadata storage and K/J arithmetic assessments remain applicable because their source and wording are unchanged. No extra release failure, parser, Source operation, quota, error ordering, leaf or count policy is introduced by this revision. No compilation or runtime was performed or inferred. Actual A10, source application, semantic/resource qualification and all original remaining gates remain due.

Defects:1, the single retained sentence in D1. Smells:0. Nitpicks:0. END.
