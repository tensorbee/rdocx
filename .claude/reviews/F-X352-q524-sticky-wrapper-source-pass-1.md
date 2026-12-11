# F352 Q524 sticky-wrapper source, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Independent changed-source review of q524_test_correction's sealed candidate. I authored adjacent F352 research and Q504 supporting contracts, but not these test edits or their execution. Those earlier artifacts are not independently recertified here. No source, Rust or live-tree action was performed.

## Authentication and protection

Authenticated all 12 MANIFEST members against bytes and SHA-256, including manifest hash `7e918733fd475e6f8bc698ca1339fd248759bf327827019a831b4b27de26c148`. All 14 PINS inputs and 11 outputs match. Prepared Template is 247,106 bytes with SHA-256 `ac5e8e76dfd9bf43ed84eb5d078d6a94c3f1a7379a29bb8097333c13492425c8`.

Reconstructed the complete Before image by reversing the two literal edits. Both directional unified diffs exactly match the actual images. Complete bytes outside the single new sticky test are identical. Compared all 5,567 virtual roster rows: only Template changes, with the other 5,566 complete rows and modes identical. Native and lower sources remain pinned unchanged. These are derived rosters, not a fresh live-tree inventory. See `.claude/scratch/F-X352-q524-sticky-wrapper-source-prep-20261121/PROTECTION.json:1` and `SOURCE-PROOF.md:23`.

## Exact changes and first-error behavior

At prepared `.claude/scratch/F-X352-q524-sticky-wrapper-source-prep-20261121/prepared/crates/rdocx/src/template.rs:6242`, find_map evaluates the same repeat_source call once per iteration over the unchanged 10,000 bound and stops at its first Err. Successful returned Sources still drop within their iteration. The first actual error is now retained, printed and matched by borrowed reference against the exact public InvalidValue variant and canonical payload. No post-error repeat or new operation is introduced. A different first error fails this assertion before reaching the wrapper. All-success exhaustion fails the explicit premise.

At prepared Template `:6254`, the original three-piece compose_sources call, Source range, wrapper bytes and mandatory Err expectation remain exact. Only its old substring assertion is replaced with the printed actual Debug error and exact typed canonical matcher at `:6259`. The first error's longer test-only String lifetime is explicit and supplies no work or input credit.

The pinned producer supports this precise expectation: `.claude/scratch/F-X352-q504-causal-index-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs:4206` sets normalized refusal before returning the canonical error, and `:4941` canonicalizes writer_error when refusal is sticky. The wrapper preserves its assembly-before-refusal sequence at `.claude/scratch/F-X352-q493-q497-namespace-source-revision3-20261121/before/crates/rdocx-oxml/src/document.rs:7454`. Its earlier assembly and other reached errors are not caught or rewritten by the test. Thus the assertions expose a different producer honestly rather than classifying any Err as resource refusal.

## Disposition

The two bounded changes implement the selected stronger test oracle without changing production wording, operation/source identity, wrapper behavior or other tests. Source feasibility is supported. Actual compilation, first reached error values, sticky-control success and later unrun bodies remain unproved for this candidate. Historical unprinted errors are not reconstructed as observations. No repair, funding, SourceReady, provider or full-feature acceptance follows.
