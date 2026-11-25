# F-X397, Typed marker exclusion source review, pass 1

**Reviewer**: Codex INT, independent of the implementation author.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Scope

Read the actual current private typed-owner construction and strict-first fallback on frozen document086f4ca0, plus the ordinary marker producer and normalization helper. The first fixed batch after Q941 compiles and reaches the original error in all six saves. That runtime does not print the first failed fallback predicate, so this review does not claim sole observed runtime attribution. No product, plan, compiler, runtime or target change was made by this reviewer.

## D1, subtracting a typed shell compares different marker fact domains

In active F397 document.rs:4473, typed_hyperlink_owner removes an eligible hyperlink marker with complete NamespaceMarker equality against the isolated namespace_marker_without_owner_declarations result. The latter returns its normalization/closure facts, with the ordinary non-drawing case empty at:4653. The complete owner marker producer separately adds actual used-prefix facts at:4900 and:4926. For the original qualified hyperlink using the owner's relationship/opaque declarations, those markers therefore differ even for the same actual shell.

The original q shell remains in source.other_markers while its generated w counterpart remains in candidate.other_markers. Their differing raw names cause typed_hyperlink_owners_match at:4487 to fail the very equality that should apply only to markers outside the already qualified typed shells. This is a concrete implementation contradiction with the approved token relation, without proving this is the only remaining reason for the save errors.

Exclude only the exact source ranges of finite-qualified actual hyperlink shells while collecting that owner's markers. Use offsets bounded to the same current owner byte image. Ordinary callers must retain their existing complete marker behavior. Keep every other marker's full raw bytes and namespace facts unchanged. Do not replace the faulty comparison with unscoped raw-byte subtraction: a distinct marker under a foreign local shadow can have identical raw bytes and must not be removed as the qualified Word shell. A focused same-bytes/different-scope control should distinguish this unsafe alternative.

This is private typed-token qualification work, not permission to remove raw-marker checks generally, skip namespace facts, loosen opaque matching or invent source identity. The next actual result must establish what remains after this correction. Source and candidate ambiguity, current-child meaning and scoped emission checks remain mandatory.

## Smells

None found.

## Nitpicks

None found.

The review is ended and returns control to INT for registration and normal remediation. No fixed success, original18, scoped gate, microscope completion or final acceptance is granted.
