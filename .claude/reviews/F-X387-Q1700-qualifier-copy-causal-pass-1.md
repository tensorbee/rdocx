# F-X387 Q1700 qualifier copy prefix, causal pass 1

Independent reviewer: Root. Frozen Source30 AFTER-comparison.rs in `.claude/scratch/F-X387-Q1700-source30-20261130/` is the source authority,4d4e3ce1. Read-only assessment. Findings: one additional consumer of the EXISTING Q1700 defect,0 smells,0 nitpicks. No new finding ID is assigned to the same incurred-copy/failure-prefix invariant.

## Defect, retained Q1700

`AFTER-comparison.rs:14847` obtains an owned constructor original through control_original. The producer branch clones its path/opening vectors. At :14850 the qualifier separately clones the original path for its index key. At :14870 it clones the parser path, and :14877 clones the resulting path for lookup. Fallible node, path, lookup, owner and model checks can return None after these copies.

The original-path contribution at :15156 is observed only after a site succeeds. It cannot account for a rejected prefix or serve as one observation for the distinct constructor, index, lookup and site copies. The immediate observation fixed inside control_physical_proof does not cover this direct control_original caller. Existing projection visits describe different work.

Apply the same Q1700 rule: observe each actual owned copy at incurrence, keep its capacity and entry units separate, and preserve the failed prefix. Remove only superseded success precharges to avoid double counting. Preserve old qualification Results, original tests and unchanged allowances. No Source, parser or accepted domain is added by accounting.

The Source31 author independently identified this partition during the Q1701 parser-copy audit and is covering it in the same bounded work-accounting repair. This report records source-backed provenance, not approval of an unseen patch or a new runtime result. Source30 Q1700's reached direct-helper block remains valid for that helper, without claiming all consumers passed. Applied Source31 review and actual work/refusal controls remain required.

## Smells

None found.

## Nitpicks

None found.

END causal assessment without source edits.
