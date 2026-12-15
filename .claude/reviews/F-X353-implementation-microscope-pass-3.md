# F-X353, Implementation microscope, pass 3

**Reviewed**. Working diff on `work/f-x353-codex` at `005454edbb7736f4de8b506a887ed507563a099c`. Binary diff SHA-256 `04bd36f7c7c806ff67a1388a09c31ddfddd873033a8fd50619e966c771c258c8`. Full-index binary diff SHA-256 `cff810e9f7e621f502ddb2d233ba6431b9560d36ee71d2422bf2b1f7885e714b`. The diff covers 19 existing files, with 8,633 inserted and 1,216 removed lines. The approved design includes `70bdca86d` and `821e50aac`.

**Verdict**. One defect, zero smells, zero nitpicks. D1 remains open at seven public wrappers in four boundary families. D2 through D5 remain closed.

## Defects

### D1, Scoped preparation, accepted-run installation and literal editing still flatten reached writer refusals

`.claude/plans/F-X353-design.md:3011`, `crates/rdocx-oxml/src/text.rs:5393`, `crates/rdocx-oxml/src/document.rs:11704`, `crates/rdocx-oxml/src/document.rs:11758`, `crates/rdocx-oxml/src/document.rs:15411`, `crates/rdocx-oxml/src/document.rs:16634`

The paired Body, note, comments, glossary and formatter paths now select Classified on the real Word writer lease. Their selected causes survive the substantive constructor reservation and subsequent paragraph error wrapper. The following entries share legacy-mode cores with their ordinary adapters and still let a reached normalized-work refusal escape as an outer error. Each trace starts at an actual selected public wrapper and reaches an existing producer. The in-tree non-note writer control at `crates/rdocx-oxml/src/document.rs:53862` does not invoke these entries.

| Public outcome entry | Reached producer and lost cause |
|---|---|
| `prepare_template_field`, `prepare_template_field_from_read`, `prepare_template_field_from_read_with_preservation` | The frozen path at `crates/rdocx-oxml/src/document.rs:11729` and both read paths through `crates/rdocx-oxml/src/document.rs:11989` call preparation on the actual lease without selecting mode. Actual `normalize=true` recursively visits the nested instruction and cache owners and normalizes the changed Field at `crates/rdocx-oxml/src/text.rs:3309` and `crates/rdocx-oxml/src/text.rs:3342`. Any reached normalized constructor or sink refusal leaves the boundary via bare `?` at `crates/rdocx-oxml/src/document.rs:11737` or `crates/rdocx-oxml/src/document.rs:12024`. Both sites also need to preserve the private cause if mode is selected. |
| `install_template_prepared_fields` | The typed and ordinary initial entries share one core at `crates/rdocx-oxml/src/document.rs:11770`. It builds the emission at `crates/rdocx-oxml/src/document.rs:11855` before any mode selection. A real changed prepared Field under an accepted Revision run takes the scoped replace at `crates/rdocx-oxml/src/revision.rs:1165`, emits mapped paragraph content at `crates/rdocx-oxml/src/revision.rs:1432` and performs the original inner XML reservation at `crates/rdocx-oxml/src/revision.rs:1489`. The final decoder at `crates/rdocx-oxml/src/document.rs:11872` and `crates/rdocx-oxml/src/document.rs:11882` already exists, but the emission was created in Legacy mode. |
| `replace_block`, `replace_block_with_literal_input` | Both actual typed routes enter the same unchecked mode at `crates/rdocx-oxml/src/document.rs:16714` and propagate with bare `?` at `crates/rdocx-oxml/src/document.rs:16739`. An actual matched literal in a Field wrapper obtains the existing emission and replaces the accepted run at `crates/rdocx-oxml/src/placeholder.rs:2289` and `crates/rdocx-oxml/src/placeholder.rs:2319`. A changed selected paragraph or container also enters modeled block output at `crates/rdocx-oxml/src/placeholder.rs:3580`. The outer final Vec bypass does not exempt real inner Field reservations reached from that write. |
| `replace_original_template_literals` | The typed and ordinary entries share `crates/rdocx-oxml/src/document.rs:15424`. A matched original textbox literal causes the real model paragraph write at `crates/rdocx-oxml/src/placeholder.rs:4617`, then `crates/rdocx-oxml/src/placeholder.rs:5053` explicitly calls the Legacy adapter at `crates/rdocx-oxml/src/text.rs:6382`. That adapter unwraps the cause before the outer decoder at `crates/rdocx-oxml/src/document.rs:15451`. The changed textbox table and control paths share the same adapter at `crates/rdocx-oxml/src/placeholder.rs:3178` and `crates/rdocx-oxml/src/placeholder.rs:3285`. |

Select the existing scoped writer mode on the actual lease before building nested emissions and carry the tagged cause at each old writer boundary. Preserve the genuine old Legacy error and first reached error. Include independently warmed cases whose ordinary allowance is spent after successful setup, a changed admitted Field or matched textbox with an actual reached reservation, and genuine ordinary structural or membership failures. A bare wrapper signature assertion does not discriminate these paths. The report identifies the missing propagation from source inspection. It does not claim a fresh executable RED for these seven wrappers.

## Callable and lens coverage

I compared the entire linked 53-callable roster in `/private/tmp/f353-external-exact53.rs` against the actual private entry families. Output roots for the model paragraph, model Body and document, read-backed document and both Body interfaces, modeled and read-backed notes, modeled and read-backed comments, changed glossary, and ordinary and related formatting now select the writer mode on the actual lease. The constructor refusal is tagged at `crates/rdocx-oxml/src/text.rs:7390`. The writer adapter retains the selected class while restoring the existing error shape at `crates/rdocx-oxml/src/text.rs:18542`. The preceding table lists the remaining reached nested-writer exceptions.

The lexical/recipe, scoped transport, direct source-copy, compose/wrap, share/finish, inbound reads, text discovery and optional namespace read callables were also checked for this writer invariant at their actual entry boundaries. In particular the optimized textbox discovery prefix stops after actual model and namespace admission, retained-root map validation and planning at `crates/rdocx-oxml/src/text.rs:40695`. Its textbox walker has no operands and the discovery branch returns zero changes before the changed writer at `crates/rdocx-oxml/src/placeholder.rs:4168`. This path does not establish a further instance of D1. This source inventory is separate from per-seat runtime qualification.

Correctness, requested behavior, alternate entry routing, architecture, budget and lock behavior, hygiene, OOXML fidelity, ordinary error behavior, HLD and test scope yielded no separate findings. The approved four HLD files are present in the worker diff. `git diff --check` passed. There were no untracked Git files or a generated `samples/` directory in the worker checkout. The mutation controller uses disposable source trees and the current receipts record the exact build and test outcomes. The external binaries, control sources and logs serve the current review. Keep the source identities and evidence upon sealing and remove disposable binaries.

## Closed findings

- D2. The same actual lower external witness still reports 142 copies for a stale clone, 142 for a superseded read and all 256 for the genuine current read. The read generation and exact immutable carried proof remain in the reviewed diff. No widening was found in the writer changes.
- D3. The wrapper paths still qualify the actual destination and balances before the Body producer and complete only after success. The relevant checks remain among the 19 passing scoped controls. The explicitly accepted BTreeMap limit remains documented in `.claude/plans/F-X353-design.md:2060`.
- D4. The current external allocator targets the same actual 448-byte optional namespace paragraph-row request. The reached denial still leaves the successful returned model current and returns optional `OutOfMemory` outside it. The Native consumer observation specified by `821e50aac` remains due.
- D5. The obsolete scripts from pass 1 remain removed. The current review found no new unmanaged output from a reviewed test.

## Evidence and remaining qualification

The supplied scoped log reports 19 passing controls. Scoped Clippy finished successfully. The external Rust client compiles and links 53 exact callable signatures and executes the lexical and scoped rewrite controls. The current mutation summary reports 18 assertion failures on their selected controls, with no survivor, and the detached baseline reports 19 passing controls. These logs are tied to the same frozen diff. The external callable listing links both finish signatures and executes an unaliased finish. The actual aliased finish control is in-tree at `crates/rdocx-oxml/src/document.rs:52008`.

| Evidence log | SHA-256 |
|---|---|
| `/private/tmp/f353-wide-writer-tests.log` | `9fb30d219c5d05206c671607b6c7290f863d0888028bc88c0e5639d2fd9d79f8` |
| `/private/tmp/f353-pass3-lint.log` | `e6f0a5ba1e7bddbdfc5ffc7bd13411143a463604454c3f2aa494cc86e3ba71c0` |
| `/private/tmp/f353-pass3-external.log` | `147188251b754959573ad702c42f822a363737bb105b2616d16a3c47d82aea14` |
| `/private/tmp/f353-pass3-mutation-summary.log` | `d4bdfc39d08910352cddf28e1f83c0ccb47c205627e47a721b6692f0f76de919` |

I did not run Cargo or change source in this pass. The logs do not establish the entire provider acceptance or mutation matrix, including every shorter, kept and longer materialized image and joined Pending priority case. The independent same-prefix Native provider interaction, later F-X333 consumer routing and installed Python, integrated hash and sprint gates also remain separate from this finding.
