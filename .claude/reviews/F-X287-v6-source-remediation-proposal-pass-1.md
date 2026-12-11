# F-X287 v6 source-remediation proposal, pass 1

**Reviewed**: Three proposal documents, source pins and actual A guard difference in `/private/tmp/rdocx-s961-f287-implementation-1/v6-source-proposal`. This is a bounded pre-code contract review, not an implementation or runtime approval.

**Verdict**: 1 defect, 0 smells, 0 nitpicks. D5 remains open.

## Defects

### D5, unknown opaque prefix lists are missing from endpoint dependencies

`/private/tmp/rdocx-s961-f287-implementation-1/v6-source-proposal/D5_ENDPOINT_IDENTITY_PROPOSAL.md:7`

The proposed collector covers prefixed QName values, the default namespace for bare QName-like values and explicit known MC lists. It does not cover a bare NCName in an UNKNOWN opaque attribute as a possible prefix reference. For example, an unchanged endpoint can carry `e:prefixes="q r"` while an inherited `xmlns:q` changes. Element and attribute names, default namespace, raw endpoint bytes and the explicitly handled MC attributes can all remain equal. The proposed dependency set can therefore classify the endpoint as identical despite an actual opaque prefix-list dependency changing. This is a source counterexample, not an executed admission or product failure.

The actual reader recognizes custody through qualified Word names and attributes without limiting other endpoint attributes to an understood schema at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x287-codex/crates/rdocx/src/comparison.rs:4685`. The existing relocation contract explicitly preserves prefixes used only in opaque values at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x287-codex/crates/rdocx/src/revision.rs:2499`. The adopted endpoint identity rule preserves exact owned metadata at `.claude/plans/F-X287-design.md:139`. The proposed unused-declaration exception must not discard those dependencies.

Close the proposal by conservatively treating each possible bare NCName token in unknown values as both a potential prefix reference and a potential default-qualified name, retaining explicit bound/unbound facts. Actual local declarations must win. Include an unknown opaque bare-prefix-list rebind discriminator alongside the existing QName-value, default-binding and local-shadowing controls. This does not require interpreting the opaque schema or granting it ownership. A declaration is unused only after the conservative dependency test excludes it.

## Other assessed scope

No additional correctness or contract finding in the property-marker proposal. Its constructor restriction is material: `CT_Revision::from_raw` supplies the fixed constructor path at `crates/rdocx-oxml/src/revision.rs:447`, and the Empty branch initializes all three pending flags false and read context absent at `crates/rdocx-oxml/src/revision.rs:560`. The existing equality compares complete namespace entries with multiplicity at `crates/rdocx-oxml/src/revision.rs:373`. The proposal retains the old Debug residual for other properties and nonempty revisions, rather than extending that equality to private Field or arbitrary revision state. Its exact paragraph and original marker ordinals preserve source order and multiplicity.

The proposed producer plumbing covers the current guard constructor and recursive host producer at worker `comparison.rs:9318`, the independent alignment projection calls at `comparison.rs:9502` and `comparison.rs:9515`, and the source-snapshot boundary at `comparison.rs:9636`. Existing Field observations and their separate validation remain required. No new Source authority, persistent cache or public API is proposed. Concrete implementation conformance, allocation behavior and sensitivity controls remain unexecuted.

No additional test-premise finding in the two-table correction. The retained sole-table carrier at worker `crates/rdocx/tests/integration_test.rs:41425` supplies the actual row-revision grammar. The failing two-paragraph carrier is at `integration_test.rs:41942`. The existing adjacent-paragraph rule at worker `crates/rdocx/src/revision.rs:2800` explains why its relocation assertions were not reached. Replacing the two selected containers with supported rows preserves the proposed nine-revision/eight-selected discrimination without relaxing that renderer. The new fixture admission, relocation order and final XML assertions have not run.

Panics: 0 additional findings in the proposed scope. OOXML: D5 above, 0 additional findings. Tests: 0 additional findings. Structure: 0 findings. Smells: 0. Nitpicks: 0.

## Authentication and retained evidence

The packet manifest SHA256 is `57dc8e16005f95752462adffd84454859e2fe08ed49e0fe47007b9669eb27b48`. All five declared member hashes match. All eight SOURCE_PINS entries match the actual F287 worker, including comparison `04c708a9621be5843e8d921da7432b7b04c1024fa323de4e429234be0781b769`, integration `a32c20ce9f66a543c7c6dd086f429e0e0720e2ea6e559597c72ea04290a8eac5` and approved plan `d87375777af4e0635b24bd8112407195c2181398eb9d5b533ddbf03b5998592b`. Worker citations above refer to `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x287-codex` at those pins.

The actual A diagnostic receipt is `native-green-5-A-diagnostic-1/RESULT.json` under the same implementation evidence root. It records exit101, diagnostic-only execution and the retained v5 artifact `ad1e5652b300e2769e40dc941d2eb5e46e9e43c146e5ccbbeb13bfab9362aa58`. Its stdout independently hashes to `5ee2193dda5d353d974209c0e1699e845d370e8be024bd12dcf278f86a22a4db`. Static comparison of its actual/wanted diagnostic strings shows identical residuals after replacing only the prefix-list fields, two corresponding lists per side, one reordered pair and one exact pair, with equal complete entry multisets. This corroborates the bounded constructor proposal and does not convert that failed acceptance into a pass.

All v3/v5 failures and prior review findings remain retained. The actual v5 cohort remains 35 PASS and 3 FAIL. No new source, fixture, runtime, schema, native, installed, typing, package, WASM, hash or final acceptance evidence was produced. Original 45A/14G, Q28 and all final debts remain unchanged.
