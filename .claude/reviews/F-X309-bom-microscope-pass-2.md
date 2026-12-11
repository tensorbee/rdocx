# F-X309, affected CLI carrier microscope, pass 2

**Reviewed**: Only the frozen repair in `crates/rdocx-cli/tests/integration.rs`, against the exact failed CLI carrier retained under `/private/tmp/rdocx-s961-f309-implementation-1/cli-carrier-correction-1`. One file,34 insertions and30 deletions in one helper hunk. No production, dependency, API, Native/Python carrier or HLD change. No compiler, product import, test, CLI or controller was executed by this reviewer.

**Verdict**: 0 remaining defects, 0 smells, 0 nitpicks in the affected source repair. Actual D1 test setup failure is recorded below and source-corrected. Corrected CLI build, three tests and scoped lint remain unexecuted. This is not a retrospective CLI pass or completion of F-X309.

Source citations are relative to `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x309-codex`. Evidence paths are relative to `/private/tmp/rdocx-s961-f309-implementation-1`.

## Defects

None remaining in the reviewed affected source delta.

### D1 history and disposition, undeclared zip crate in CLI test helper

The actual prior CLI producer exited101 with E0433 at integration.rs9434 and the other new zip references. `rdocx-cli/Cargo.toml:41` has no direct zip dependency. The raw actual failure remains in `public-green-1/cli-build.stderr` and its zero-Python/failed-build phase rows in RESULTS.json. CLI tests and CLI lint did not run in that attempt.

The pass1 report remains unchanged at SHA256 `c625ea07bd8e4666cf14e0c233c6bb4e011eb98bc0d796329333851be1d8422d`. Its clean CLI test-source assessment was incomplete and is superseded by this actual setup failure and affected review. The original zero finding count is not rewritten. The unaffected production/invariant assessments are not discarded solely because a test dependency was missed.

The new helper removes all new zip crate references. It uses the existing direct oxml-opc dependency and publicly exported concrete types. This closes the identified missing-dependency source cause without adding a dependency or changing product behavior. Actual compiler/runtime confirmation of the corrected helper remains pending.

## Smells

None found.

## Nitpicks

None found.

## Authentication and applicability

TEST_ONLY.patch hashes to `804ced54cb7355f66e4c2fc598f1b223c8652e9a2f91172d79fe0646cd862f07`. Its complete diff exactly matches before-integration.rs to after-integration.rs. APPLICABILITY.json hashes to `ddce525675b4959d8c8c5eaa900ee6341e42c702f6bccdcaaeb56f056c9ef0b4`.

The actual failed formatted carrier hashes to `471c0144da3718f3a194509b96628a59bdd5eddb5d9592b509b0815153f422fe`. The corrected frozen copy and worker both hash to `7217cdc3d2a9b749218f716739aff90d15253d7941cb41a8c699daedc1e0136b`. All240 current declared source/input hashes match. Comparing the actual Native-green formatted map with this map yields exactly that single CLI carrier difference. The other239 inputs are exact, not a false all240 equality claim.

Native-green RESULTS records zero exits for Native/integration build, collection and execution, affected check, Native strict Clippy and fmt. Public-green RESULTS records Python0 followed by the real CLI-build101, with all recorded guards true. The actual Native10/integration1 and installed Python11 evidence remains at its original source/artifact identity. This test-only delta does not reidentify or rebuild the prior wheel. Fresh affected CLI execution still needs its own actual artifact, membership and outcomes.

## Not found

### Correctness and concrete API availability

No API or dependency finding remains in this hunk. `OpcPackage` is already imported at integration.rs7 and oxml-opc is directly declared at Cargo.toml46. Its public `new`, `from_reader`, `set_part_rels` and `write_to` methods have the used concrete signatures (`crates/oxml-opc/src/package.rs:95`, `:303`, `:649`, `:696`). `ContentTypes` and `Relationships` are public exports (`crates/oxml-opc/src/lib.rs:18`, `:24`). ContentTypes has actual PartialEq/Eq and public from_xml, while Relationships has public from_xml/to_xml. No transitive crate import is assumed.

The fallback builds two raw story parts and the three package-control entries through these APIs (`integration.rs:9434`). Both stories preserve the original literal XML and selected signature. Relationships retain their parsed source bytes while unchanged, as the actual to_xml implementation checks at `relationship.rs:488`. Content types intentionally use typed equality because the public model does not expose their original raw source (`content_types.rs:93`). The ordinary OPC writer emits content types, root relationships, one document relationship part and the two raw parts through its existing entry builder (`package.rs:504`). No new ZIP or XML writer is introduced in this carrier.

### Contract and source identity

No input-authority substitution finding. The configured route still reads the same externally authenticated original three ZIPs through RDOCX_FX309_INPUT_DIR (`integration.rs:9425`). It does not regenerate those inputs or silently fall back after a missing file. Their full original five-member byte authentication remains in the existing factory/input receipts and qualification controller.

The no-environment route is explicitly a self-contained transport derivative, not the original reporter ZIP byte identity (`integration.rs:9431`). Content-type serialization may differ lexically while retaining the exact expected model. The helper checks exactly two ordinary parts and one part-relationships owner, actual relationship source bytes, typed content types and the two raw story parts with the exact selected BOM (`:9452`). It does not relabel that derivative as native/factory custody or use generic XML normalization to conceal a product output delta. The original five literal member factory and configured original3 selection roles remain intact.

### Panics, OOXML and test membership

No additional panic/OOXML finding in the affected helper. It is fixed test construction, with existing unwrap-on-setup-failure behavior and literal case indices0..2. Errors cannot turn into an empty/default successful fixture. The existing public OPC parsers preserve namespace/type validation and resource handling. No production admission predicate or parser is changed.

The two original CLI tests retain all three selections, actual status, both body/header text, empty stderr and immutable input checks. Their output paths remain owned by the existing TempWorkspace and actual main harness (`integration.rs:9476`, `:9494`). The third all-story CLI case is unchanged. The helper still uses the actual CARGO_BIN_EXE_rdocx through the existing cli function, not a retained predecessor harness or alternate executable (`integration.rs:36`). Exit0 alone remains insufficient. No assertion, named case or error outcome was removed to obtain a favorable result.

### Structure and unchanged review scope

No structural finding. The repair changes one existing test helper and adds no module, API, dependency, trait, feature, cache or shipping behavior. The approved coordinate-only production mechanism and five HLD paragraphs remain outside this delta and retain the applicable pass1 source assessment. The meaningful affected change is specifically the previously uncompilable CLI fixture transport.

## Remaining evidence

Corrected CLI build, exact three-test membership, all assertions, scoped strict CLI lint and no-environment derivative behavior are not observed yet. Their actual failures must remain failures. No Source, schema, native application, output-byte or qualification result follows merely from this source review.

All prescribed final SDK3.0.1 Microsoft365 MaxErrors0 complete-error checks, opaque/member preservation, verified package/archive/size/inventory, installed payload/RECORD/stub/typing, applicable WASM/hash and full/sprint union obligations remain pending. No new Word/render/performance/RSS campaign is added. The review ends at this file without code changes or runtime execution.
