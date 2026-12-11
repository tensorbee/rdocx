# F-X388 Q906 indexed ZIP name source pass 1

## Result

**0 defects, 0 smells, 0 nitpicks.** The affected ZIP API correction is coherent and preserves the previously assessed diagnostic contract. This is a source assessment only, not compilation or Q902 differential closure.

## Scope and authentication

Read HANDOVER first in the active F388 worker's immutable `.claude/scratch/F-X388-Q906-indexed-zipname-source-20261125`. All nine ordinary members authenticate against manifest SHA-256 `e3ca6c3169b5fe66ddcea54acd9e7aad32c55aa862e00ce68606cb130eea2fda`.

The before tail equals the entire previously reviewed Q904 tail. The corrected tail SHA-256 is `53d66526573a436c4fbc4c2ee846f18fbe997ba168de74ec3365d3851bc9f9f7`. The exact one-call forward substitution and inverse reproduce the complete before/fixed tails. Both regenerated Base/current WITH-TAIL images contain the identical corrected tail once. Each equals its predecessor image with only that replacement. Removing the tail recovers the exact original Base/current comparison image, and both whole-file hashes reproduce SOURCE-EQUATIONS. All other Base/current source identities are unchanged.

## API and preservation assessment

At `F-X388-Q906-indexed-zipname-source-20261125/TAIL.rs.txt:76`, the expression now handles the actual `Result<Cow<str>, ZipError>` from entry.name(), requires success with an explicit capture assertion, and consumes the Cow into an owned String. It no longer tries to clone the Result. Ownership of the decoded name ends the entry borrow before its mutable payload read. There is no lossy conversion, empty fallback or alternate entry selection.

The original captured name, entry ordering, payload read, file naming, digest input, output index and equality assertions are preserved. The correction affects neither the Q904 formatter nor the four input ZIPs, public compare/resolve operations, options/author/time, error observations or complete archive/payload comparisons. The previously assessed exclusive epoch, prerequisite and all-exit restoration protocol remains unchanged. No new source authority, helper, dependency, module or public API is introduced.

## Findings

Defects: 0.

Smells: 0.

Nitpicks: 0.

## Limits

Root reports the preceding Base CHECK exited101 with E0599 before LIB, body or current epoch, followed by exact current8 restoration. Its pinned failed epoch remains historical unqualified compilation evidence. Earlier source reviews did not establish a successful compile. This affected pass neither reran nor independently reclassified that failed execution.

No Cargo, test, helper, controller, executable, source swap or live product/target query occurred in this review. Actual corrected CHECK, build, positive catalogue, body, input/output comparison and restoration evidence remain required. Reuse the unchanged Q902 public API/input/error/protocol assessment and Q904 formatter assessment without another broad confirmation pass. Q902, scoped verification, full affected microscope closure and final obligations remain open until their actual evidence qualifies.

END.
