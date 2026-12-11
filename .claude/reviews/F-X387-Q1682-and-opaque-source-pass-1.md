# F-X387, Q1682 and opaque applied source, pass 1

**Reviewed**: Source23 `SHIPPING-DELTA.patch`, one source file, 713 added and 25 removed lines against shipping Source20. The complete patch has 899 lines. Four new tests and three new test setup helpers are included. The requested Owned.diff is supplied under the packet's actual name `SHIPPING-DELTA.patch`.
**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Custody

This is a separate independent applied-source review after the ended direction review. The reviewer authored no F387 implementation or proposal. Governing plan remains `6d0c58a3121eb886c1646f1148d80232671d23f288c0467ce98cd33375fd6e27`, canonical Root HEAD `c268196fa1d0070af45a56a1d9e2de51e4aad7e2`. F-X387 remains in-progress. Unrelated current canonical changes were left untouched.

Authenticated all 24 manifest members by byte length and SHA-256. Manifest is `0679aea22b95eba44b458c7966d0118a3d48b9532349a53871a508b774a0a76d`, handover `4cb9e830a40b80b3cfa766a4c7792c411cfb349cec8215dcdf22bc54389b9670`. Frozen `comparison.AFTER.rs` and the yielded worker file both match `28867ae3fccba350ada7d29a4891eef088a5b9fbb451048883a76eb2624c596f`. Worker progress matches `d07a432e7dc234b9a81a6f0bdbe71d9bf9fd271242b6a5786088dd6bb2b638e7`.

Compared the actual before/after full maps, each has 7109 members and only `crates/rdocx/src/comparison.rs` changes. Read restoration, preservation, source notes, initializer/caller census and progress addition. Source22/21 temporary restoration is explicitly separate from retained Source19/Q1675 shipping work. No Cargo, product runtime, target probe, source edit or scratch edit was performed. No held worktree was read.

Unless a frozen packet path is written explicitly, source line references below bind the yielded F387 worker's `crates/rdocx/src/comparison.rs` at the authenticated Source23 hash.

## Defects

### D1, classifier scalar observation omits the whitespace eligibility scan

`.claude/scratch/F-X387-Q1682-model-coverage-source23-20261130/comparison.AFTER.rs:13552`

`normalized_content_width` calls `ignored_run_content` before entering the newly observed scalar filter at line13560. With `ignore_whitespace=true`, `ignored_run_content` scans text using `text.text.chars().all(char::is_whitespace)` at line29452. Those visits are unobserved. For a genuine all-whitespace Text value, the classifier performs the entire scan and returns width zero before incrementing `classifier_text_scalar_visits` at all. For a value with a whitespace prefix followed by a non-whitespace scalar, the eligibility prefix and first non-whitespace scalar are also missed before the later full filter scan is counted.

This contradicts the applied progress claim of actual classifier scalar visits and leaves real added classification work invisible on an admitted ignore mode. It affects observation correctness, not XML output or Source authority. The new plain/control partner at line42418 uses default options, so its exact two-scalar assertion cannot discriminate the omission.

Observe the actual whitespace eligibility scan at its executing site while preserving its current short-circuit order and Result. Do not infer a full length, add another traversal or replace the existing normalization behavior. Add directed all-whitespace and prefix-then-non-whitespace partners under `ignore_whitespace=true`, plus the inactive/default partner, to distinguish the scans actually performed.

## Smells

None found.

## Nitpicks

None.

## Coverage ownership and lifetime assessment

The Q1682 change is in the actual recursive prepared-child bind at line19323. Existing kind, instruction-name, cached-value and occurrence checks still precede the new move. The move at line19405 uses the exact prepared key, requires both guard modes, matching current role/story and the unambiguous association just rebound to the actual original alias. It refuses to replace an existing destination entry. Removing the actual producer entry makes the handoff one-use. Missing or ambiguous coverage remains unavailable.

Coverage owns vectors, modeled property values and control strings. It does not borrow the temporary prepared paragraph. Moving that value extends the actual producer storage to the original alias frame without another cached-owner getter, model parse, Source capture or content-keyed reconstruction. Existing nested recursion and old cardinality Results remain. The new gate does not grant physical source or receipt authority. Later display qualification and strict source/policy joins remain necessary.

The six coverage metrics distinguish moved vector capacities, control String lengths/capacities, map capacity growth in entry-size units and actual storage-census visits. `moved_storage` at line10973 explicitly does not claim nested CT_RPr heap enumeration, allocator overhead or unique allocation. Its checked arithmetic invalidates the observation instead of changing product Results. The map insertion and its observation occur before later old recursion errors, preserving prefix work. No additional defect was found in this ownership or storage handoff.

## Shared shortcut and error-order assessment

The lazy closure at line26245 caches the paired classification decision. It classifies original first, edited only when needed by the actual OR, and reuses the result if the later paragraph candidate is reached. The first candidate still requires non-leaf mode, no active inner policy, coalesced equality and supplied original source before classification. The second still checks typed equality and both actual paragraph source operands first. Capturing the copied options reference avoids holding a metadata borrow across mutable publication.

Both weak paragraph returns are now vetoed by nonignored Fields. All five production paragraph callers remain shared: body line24299, aligned cell line32617, ordinary cell line33031, control paragraph line33784 and tracked cached result line36891. The generic coalesced predicate and held-owner policy are unchanged. Existing granular and complex Field exclusions remain at lines26658 and29503. Table, row and cell structural checks and direct control-run Field dispatch remain in their existing order.

The Field veto at line35313 borrows both old fact Options once and reduces them to equality and presence. None/None retains its old typed no-op. Some(empty), one-sided capture and two-sided capture cannot obtain authority from filtered legacy equality. Both old observed writers, form parsing and effective-instruction comparison remain before this decision. The existing raw selectors remain once each in the same-form route. Failure to select raw source does not restore shortcut permission. Source, role, constructor, arena, physical range, receipt and policy checks remain intact downstream.

The independently qualified textbox proof remains first. Bookmark qualification retains its old position and Field exclusion. Body exact-source plus external-binding qualification, explicit both-ignore behavior and the ignored-Field original writer remain unchanged. Empty-snapshot classification does not parse captured XML or a cached Field owner and creates no metadata facts. No new output, schema-order, borrow-lifetime, panic or Source-authority defect was found in these shipping changes.

## Counter and test census

Independently compared the work struct and sole explicit TLS initializer: all 103 fields have matching initializer entries, including all 13 additions. Resets continue through Default and reads copy the existing work owner. SourceMetadata has its one definition and Default constructions. The cfg(test) normalized-width operand is supplied at its sole caller. Boundary filter observations count rejected attempts as well as reached controls. The scalar exception is D1 above.

Read all four new test bodies and their setup helpers:

- The actual ordinary/nested coverage test covers both roles, literal two-run and one-control coverage, slot facts, actual occurrence/association/graph presence, complete display slots/provenance, foreign equal-byte identity rejection, role mismatch, missing coverage and unchanged input state.
- The later-error test constructs a real earlier nested move, then compares the later old source/model error and retains its observed prefix storage. It does not manufacture Source for the mismatched paragraph.
- The opaque public test covers body, modeled control and cell publication, the exact earned diagnostic, real paired result handoffs, ignored and both-ignore partners, donor custody and accepted save/reopen original opaque retention. Its plain/control work partner misses D1's ignore-whitespace discriminator.
- The actual source-less Field test distinguishes no retained record from either one-sided or both-sided Some(empty) records. Partial records gain no occurrence and retain the exact missing-outer-occurrence error without policy or diagnostics.

The patch preserves old test assertions, including known-format-only, unchanged, opaque-only and combined diagnostics, nested cached aliases, four-cell/public partners, raw carriers, physical ranges, aliases, textbox full-source/identifier controls and old refusal/work cases. The packet records all 277 old test-module functions byte exact. Preservation supplies no new pass. The four additions also remain uncompiled and unrun.

## Not found and remaining evidence

No additional defects were found in shipping correctness, shared-publisher coverage, Source ownership, OOXML, Result order, atomicity, borrow lifetime or structure within this bounded combined patch. No smells or nitpicks were found. D1 blocks a zero-finding applied review.

This is not the final full-working microscope or an execution grant. Original Mixed and opaque failures, new controls, existing known-positive and strict-negative partners, affected actual runtime, sensitivity, work/resource qualification, full27/original14/2134/A1-A12/44/Q195/later11, scoped/LOCAL, installed, HLD, union and final acceptance remain due. No semantic GREEN or test result is inferred from static parsing, manifests or preserved assertions.
