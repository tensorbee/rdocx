# F-303 composed Word layout microscope pass 2

**Reviewed** the remediation and its composed-layout interactions in the 11-file working diff against `9fc9399d930e361ee9c273c886636a9e2c4b1b43`, with 1005 insertions and 122 deletions. The tracked binary diff SHA-256 was `832db0ca97ae57d51f1f0d389dcef615cfc79a2d53c6b0e81b442f2c8537a84f` at entry and exit.

**Verdict** 0 defects, 0 spec or HLD mismatches, 0 smells, and 0 nitpicks in this local product pass. The combined native Word gate remains open.

## Pass 1 findings

- D1 is closed. The shared selector decodes the URI of each live named binding before comparing it. A shadowed prefix cannot qualify using its ancestor's URI. Both run-level and group-level projections use this selector. The grouped regression exercises an escaped supported namespace alongside an additional supported token. The footer regression distinguishes modern and legacy paint, checks identical deterministic PNG output for literal and escaped supported URIs, and compares retained owner XML. `crates/rdocx-oxml/src/drawing.rs:1417`, `crates/rdocx-oxml/src/drawing.rs:1642`, `crates/rdocx-oxml/src/drawing.rs:3362`, `crates/rdocx-oxml/src/drawing.rs:9816`, and `crates/rdocx/tests/regression_test.rs:447220`
- I replayed the exact installed wheel against the prior wheel using the same footer input. The prior wheel selected fallback for the escaped URI. The reviewed wheel produced the same PDF as the literal supported URI, and the unsupported URI still selected fallback. I separately checked an inherited escaped declaration and Choice-local shadowing in both directions on the reviewed wheel. All three branches matched their expected paint and retained the exact footer XML.
- D2 is closed. Both one-shot source-rewrite helpers cited in Pass 1 are absent. The installed replay probe serves the acceptance evidence and only reads source fixtures. Worktree status showed the expected tracked changes and the numbered review records.

## Related local coverage

The Pass 2 logs show 19 focused native cases, five OOXML compatibility cases, three layout structure controls, and 11 Node-backed WASM cases passing. The native cases include physical note media ownership with colliding relationship IDs, inline text-box source and decorative paint, and the existing group and chart or diagram placement controls. Scoped strict Clippy and the policy checks passed. The remediation introduces no binding signature change. `crates/rdocx/tests/regression_test.rs:446929`, `crates/rdocx/tests/regression_test.rs:447162`, `crates/rdocx-layout/src/notes.rs:230`, and `docs/hld/10-bindings-spec.md:7034`

## Native Word acceptance

The historical combined Word comparison remains red for whole-page layout and chart and SmartArt placement or labels. The local findings are closed independently of A2 and the native and integrated portions of A-B1. This record does not qualify sprint completion or claim a new native result from the remediated package. `.claude/plans/F-303-design.md:79` and `docs/hld/12-testing-strategy.md:6364`

The comparison report is `/private/tmp/rdocx-s100.HQ2ELm/target/s100-f303-oracle/f303-native-sized-composed-layout-comparison.json` at SHA-256 `320011da6268abe8509db5524b858a4949e765cf55741730b3f3b4a9934cf534`. Internal measurements are omitted.
