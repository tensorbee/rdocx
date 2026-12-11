# F-X375, integration baseline, pass 1

**Reviewed**: Source8 to Source9 integration-tests-only correction, one file,
51 added lines and 6 removed lines. The broader existing product diff and its
Source6 microscope remain separate.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

Actual independent nonauthor assessment under `/microscope`. Read Source9
HANDOVER first, repository workflow and canonical microscope instructions,
approved F375 contract, cited HLD sections, Q156 acknowledgment, progress and
runtime-evidence pass3. No source, packet, plan, progress or status changed.
Root granted the exclusive canonical writer lease for this report only. No
Cargo, Rust, test, project import, AST execution, process or target probe,
cleanup, commit or remediation occurred.

Worker-relative paths below refer to
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x375-codex/`.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Baseline and preservation assessment

`crates/rdocx/tests/integration_test.rs:53608` uses existing lower
`CT_Document::from_xml` and `to_xml` on every helper call, installs that actual
modeled main part in the existing package and writes package bytes. Lower
`crates/rdocx-oxml/src/document.rs:14504` routes `to_xml` through whole-part
serialization, whose root writer at `:14801` emits the canonical root namespace
declarations. This explicitly crosses the modeled publication boundary rather
than relying on an unchanged Native save. Native
`crates/rdocx/src/document.rs:33020` and `:33167` retain the distinct unchanged
payload save path, so another plain save alone would not establish this premise.

The first helper call at `integration_test.rs:53665` consumes the unchanged
literal fixture main part before installation. Native open, save and reopen
precede the first complete expected-model capture at `:53670`. Existing literal
control counts, coordinates, tags and complete child sequence remain at
`:53671`. The original fact extractor at `:53515` still saves and parses the
actual main part and checks all six literal unknown-neighbor subtree bytes.

The second helper call at `:53695` explicitly models the first baseline's saved
main part again. Its Native save/reopen precedes all no-op assertions. At
`:53705`, equality compares all seven complete control tuples, including
positions, raw ordinals and complete namespace contexts, against the FIRST
baseline. Complete raw extras, child sequence, tags and unrelated paragraph
bytes are compared at `:53709` to `:53724`. A baseline instability stops the
test before the first semantic setter at `:53727`.

The correction does not derive expectations from edited output, strip context,
change `PartialEq` or replace whole-control equality with a projection. The
literal XML, marker/control constructors, existing extractor and original
setter-to-end body are exact. Forward and inverse complete model comparisons
remain at `:53770` and later in that unchanged suffix. The three modes remain
span, leading and trailing. Their nine controlled output writes and later raw
fixture routes remain actual runtime obligations.

Independent byte checks verified the entire Source9 integration inverse to
Source8, all 5131 current tracked full-stat rows and all 28 packet members.
Only `crates/rdocx/tests/integration_test.rs` differs between the before and
after catalogs. The other 5130 full-stat rows, including Native product/test,
Python, lower writer, dependencies, configuration, approved plan and HLD, are
exact. The 223 other compiler-input rows are exact. Test-local concrete helper
reuse has two present calls and introduces no shipping abstraction or API.

Source9 integration SHA256 is
`2df6e14a3f11c82e89a010bf5b8cf926cc76e2f14b74b55ebefa2cdf0f6f78d0`.
Packet manifest SHA256 is
`773c9aa10582ce8b216ff92c07af52a575df2f9a13193643a50e40b1f3ac14f2`.
Tracked catalog SHA256 is
`f13036e9028378ca7820d52471f622acfda476e196ac4c1f34261f2e3674ea5e`.
Compiler catalog SHA256 is
`c78c39081084f73a9e068e79f74d8e741d319a888d9b16aef859fdf473381edc`.

## Historical Native applicability

Native `crates/rdocx/src/table.rs` remains
`ae7a39bf132e755b74179f878d0eb2a9c4c5e8f2703e2703c774410d6d59d809`
with its recorded full stat. Independently verified all 15 Source8/GREEN9
individual Native pass intervals and 22 raw bindings across the four retained
batch logs, their requests, classifications, actual exit0 and clean waited
leases. Selectors and actual source-catalog identity remain Source8/GREEN9.
This is historical evidence adoption, not execution of those tests on Source9.

The retained Native executable independently hashes
`bc2be399617eb61d53a88cf174e360e6c5f6363a600f417640007e954c09e989`,
77429352 bytes, with exact recorded full mode, mtime and executable access.
Only its durable runtime copy was read. Four pinned tool identities and 14
configuration absences were checked. Original profile, features and explicit
environment remain recorded historical facts. Future execution must recheck
relevant inputs and bind its actual configuration to these conditions.

The Source9 author preserved an initial failed applicability assertion using
the older GREEN8 artifact size. The corrected proof uses exact GREEN9 retained
bytes. Root separately reports preserving two failed authentication shape
assumptions before its successful complete authentication and Native supplement.
Those attempts are not acceptance evidence and were not rewritten. This review
does not substitute for Root's complete archive/current union authentication.

## Not found and remaining qualification

No correctness, contract, panic, OOXML, test-weakening or structural defect was
found in this bounded correction. Fixed fixture unwraps remain test premises.
Namespace context remains observable rather than discarded. Existing product
admission, first errors, atomic publication and helper policies are unchanged.

Actual Source9 typing, first modeled baseline, second modeled no-op stability,
both public integration selectors and all 15 real output files remain
UNEXECUTED. Source inspection and formatter success do not qualify those API or
semantic premises. GREEN9 remains a failed whole run with zero fixture outputs.
The 15 Native passes can be reused through the exact unchanged-input proof, but
must not be relabelled as new executions or rebuilt merely to force freshness.

A separately reviewed integration-only controller and actual Root execution
grant are still required. It must bind the new integration artifact and actual
two named outcomes while preserving the latest 3047 archive and 587 current
witness union. Installed Python, compiled semantic mutants, scoped gates,
preparation, integration and all original schema, Word, hash49, CI, SemVer,
F286, full verification, sprint review and close obligations remain pending.
This review supplies no execution authority, full GREEN or final acceptance.

Review ends and the exclusive canonical review-file lease returns to INT.
