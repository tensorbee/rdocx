# F-X352 worker microscope pass 1

Reviewed the working diff on `work/f-x352-codex`, Base `e32840bb62ba8a6f376071c0eb76233460052bf1`. The unstaged diff and worker projection have SHA-256 `aeb722a3eb784714de313d6e6e3d8fe221194dcfbff980a72f3b70a025cacd8d`. Seven files change, with 1,182 additions and 46 deletions. The exact working source manifest verified.

**Verdict** 1 defect, 1 smell, 1 nitpick.

## Defects

### D1. Two preclaim assembly files remain on disk

`/private/tmp/s962-f352-raw-composition.iupgfltt/final-field.merge:1` and `/private/tmp/s962-f352-raw-composition.iupgfltt/integration-raw-f339.merge:1` are 1,974,638 and 2,719,638 bytes, respectively. Neither had an open consumer or appeared in the active worker build or retained source manifests. The worker and the private source and patch receipts preserve the source needed for verification. Retire both assembly copies and keep the active source, test and receipt artifacts.

## Smells

### S1. Companion recording scans two complete rosters per transport

At `crates/rdocx/src/field.rs:10893`, each completed companion transport searches the related-owner observations by linear position. At `:10911`, the same transport searches the complete current import portion of the copy tuples. A legal repeated range containing many distinct section-owned Headers or Footers with normal-note references grows the number of qualifying transports, observed roots and fresh tuple rows together, so the new recording step can make quadratic comparisons before any consumer uses the records. Locate the related observation by the selected owner index. Reuse a fresh tuple index built at its actual producer, or index the current batch once. Retain exact owner, physical range, package and Source checks. Preserve tuple order and deliver any new metadata allocation failure at the existing copied-metadata boundary.

## Nitpicks

### N1. Historical Main failure reads as current behavior

`docs/hld/14-development-backlog.md:9849` describes the scalar-only nested Main range as currently refusing, immediately before the added paragraph explaining that F-X405 supplies its working empty Body publication. Date the refusal to its historical Base. Keep the intake attribution and the separately reproduced F-X352 late generated related-owner failure.

## Other lenses and qualification

- Correctness, contract, and OOXML. The importer matches the actual checked root and physical range and observes the installed package and Source while the real transport is live. Registration requires an exact fresh tuple in the current import before fallible metadata recording. Generated reentry uses the immutable pair and ordered rewritten occurrences, including qualified repeated references. An original missing Source still refuses. The new copied-metadata channel is reported after existing owner, dependency and route checks. The checked single-root inventory preserves valid unrelated XML comments and processing instructions outside the root. HLD04 and HLD10 describe those selected boundaries.
- Panics and structure. The new recorded indices originate in checked producer vectors and are used within the same import trace. Reviewed the integer remap lookup, range handling, duplicate provenance refusal, and existing publisher and formatter paths. No new public API, crate, feature or test file. The worker has no untracked or generated files and its whitespace check passed.
- Tests. Independently verified the actual claim-Base receipt `84130ee5bc247832db4ea4703e1fa58a697c8ad774d9c74c69326f6d05f1a196`. F-X405's Main control passed. The strengthened late Header selector reached six expected route/order refusals at the checked grammar owner boundary. Each preserved the exact 6,762-byte caller archive and eleven held paragraph observations and delivered zero callbacks. The selector failed at its aggregate positive assertion after observing all six cases. The exact worker build completed and early matched scopes, including all-empty, mixed late Header, opaque comment, competing companion and work/formatting priority, have passing logs. The complete worker receipt and strict lint were still pending at this pass boundary.
- Acceptance is separate from the findings. Exact worker scope, any applicable approved negative source controls and restoration, and the provider control crosswalk remain local gates. Prior private composition and stale-package sensitivity receipts retain their exact source scope. The final workspace, installed Python and applicable CLI, Word, schema and hash checks run over the integrated sprint result. No build or source modification was performed during this review.
