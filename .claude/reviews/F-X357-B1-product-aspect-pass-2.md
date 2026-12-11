# F-X357 B1 product aspect, pass 2

**Reviewed:** Only the Q1271 unit-header correction in canonical `.claude/scratch/F-X357-B1-product-review-freeze2-20261128`. Manifest `7190648fa351ba80cd95339e11a62855c10ecfb3db13e7452173b493259811e1`, all three members authenticated. Before `d671c841baebaca4d4f0574138ca2a3bea9a855d96e41ebd2be5a594d1065f13`, after `c877b7a8611f9982f67f99d65641bb7268279e600fa02aad262b43f7fc7d2782`. Product prefix is exactly 331,055 bytes, SHA `10c6f322db182b03d9e63127ce01f81f6bec0e09f039530be0c1a6b4cd3966e5`. Citations below refer to the immutable after-image.

**Verdict:** 0 defects, 0 smells, 0 nitpicks in the changed product scope. Q1271 source correction is supported. No runtime qualification is claimed.

## Qualified unit-root membership

The early return now depends on there being no qualified units, rather than no descendant roots (`styles.rs.after:1315`). Every qualified unit must also have been attempted, with the same strict Phase error for an invalid state at line 1318. This permits a genuine qualified Style with zero property roots to reach its actual unit opening without inventing a published descendant or a new ownership certificate.

The loop no longer skips units whose descendant slice is empty (`styles.rs.after:1367`). It rebases the existing actual unit range, reads its real opening and verifies containment at line 1371. The exact qualified unit header now receives the omission vector at line 1385, using the existing scope, URI, lexical and attribute checks. Consequently the actual redundant Style extra-attribute declaration from pass 1 is considered even without property children. The full styles-part root remains context rather than a newly deletable unit.

## Rollback, ordering and preservation

The header saves its omission length and namespace undo boundary before inspection (`styles.rs.after:1378`). An invalid header truncates only its own newly collected omissions and skips its descendants at line 1387. The unit scope is restored and frames cleared at line 1440, preventing a rejected or rebound unit header from leaking into the next sibling. Existing failures from checked coordinates, allocations or strict phase checks still propagate. No blanket Result conversion or pending reset was added.

A valid unit header is processed before its descendants, so its actual lexical declaration ranges precede descendant ranges. The existing physical sort, parent/end checks and final overlap check remain unchanged, including line 1443. Local rebindings remain installed for descendants and restored afterward. Only same-prefix/same-decoded-URI declarations can be omitted. Required rebindings and invalid/foreign namespace contexts remain conservative.

The complete predecessor assessment `F-X357-B1-product-aspect-pass-1.md` applies to unchanged namespace parsing, lexical slicing, descendant membership, public None/Some and pending/error boundaries, and low-level compaction. The diff contains only the qualified-unit early gate, removal of the empty-descendant skip, and header omission/rollback handling. It does not change source/fragment writers, the semantic unit reader, real producer membership or the compactor. No currently reachable redundant docDefaults attribute is inferred merely from the general unit path.

## Limits

The author is still completing tests against a separately frozen product prefix. This pass establishes changed-source closure only. Real nonempty Style-header omissions with and without property roots, required/foreign/unqualified controls, and ordinary Native consumers still require actual qualification. It supplies no compilation, output, mutation, full feature or final-gate result. Later product changes require explicit applicability reconciliation.

Only this report was written. No source, compiler, product, target, UI or stopped-work operation occurred.

END. Review-only lease released.
