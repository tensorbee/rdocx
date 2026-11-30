# F-X387 Mixed target path material, pass 1

Independent reviewer: Root. Author: f407_changed_contract3. Audit only, no source or scratch changes, build or runtime.

## Custody

Authenticated all20 members of Source28 manifest7046aff7cb6372b1be550244211044a2f161e3421aa47f9fd92e160ad26a2e28 and current comparison98f82b62aebe4fbebb19369070e1d71316368faf54c89e607a25329e64d9a7af and progress8c71686bc0dd837d6727d65446c6e4aba38a2deb8c66d8229babaabbc25d4f36. Source27 actual96504 establishes owner-path false with slot and span unvisited. No target kind was inferred.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

## Assessment

Citations bind comparison.AFTER.rs in `.claude/scratch/F-X387-Mixed-target-path-shape-source28-20261130/`. Lines9724 through9737 remain entirely inside the existing cfgtest probe and active window. They read retained target Field index, result depth, path lengths and existing claim route depth. The new starts_with is explicitly an additional test observation, at most once on the shorter path when lengths differ. It neither rereads source nor reevaluates a policy predicate. Equal lengths retain the unexamined relation code, without claiming equality.

The numeric relation codes distinguish strict prefix direction from unequal neither. They expose no path values, XML, payload, hash, pointer or source selection. The unchanged exact_field result and its later domain/direct guards do not consume these observations. Tests,105 work fields, initializer and all production decisions remain unchanged. Observation overhead is excluded from product resource qualification, and the mandatory inverse restores the earlier source before strict gates.

Verdict: 0 defects, 0 smells, 0 nitpicks. Source28 remains uncompiled and unrun. A separate single-test native request and Root execution grant must establish its actual target shape. This material cannot authorize an owner reanchor, ancestor substitution, relaxed matching rule or production repair.
