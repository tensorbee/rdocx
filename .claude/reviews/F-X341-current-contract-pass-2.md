# F-X341, current contract, pass 2

**Reviewed**: Current sole 306-line design plan against canonical source at `2e9bbe80838a1dde35ec82f78f3187d45359286f`. Plan SHA-256 `6053535ed977fd66d6a7cdf5b1833607aceae1e111d44cb252da4e8f02523040`.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

This is a design closure assessment only. It does not approve the draft, qualify providers, establish source readiness or supply runtime acceptance.

## Inputs and boundary

Read repository guidance, workflow, generated design and microscope adapters and their canonical commands, plus the relevant risk-routing, differential-testing and voice references. Read both ordinary F341 custody handovers, the existing progress checkpoint and pass 1 report, the complete sole plan, current sprint/backlog rows and named HLD sections. Inspected relevant canonical Rust and existing integration-test assertions. The explicit design-review assignment governs this pending story. No implementation microscope or status transition is claimed.

Only this report was written. No tests, compilation, scripts, controllers, probes, runtime sessions or process records were run or inspected. No held worktree was accessed. Historical numerical observations below remain statements of their recorded scope, not independently repeated results.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Contract closure

The publication repair has a concrete existing caller. Current structural publication skips a disappeared owner only when it belongs to `copied_stories`, then otherwise reaches the failing inventory lookup in `canonical_root_base`. Approach 1 widens that skip only to actual header/footer kinds. It leaves body, cell, note and text-box errors intact. Sources: `crates/rdocx/src/template.rs:3022`, `crates/rdocx/src/template.rs:2435`, `.claude/plans/F-X341-design.md:61`.

The orphan rule distinguishes three states: a still-named part is retained, a successfully prepared unnamed part with malformed or valid template syntax is removed, and an unreadable/preparation-failing unnamed part is retained under the adopted fallback. The proposed crate-private discovery helper can use the actual main-part relationships and existing `StorySource` program preparer. It introduces no public operation or binding payload. Sources: `.claude/plans/F-X341-design.md:85`, `.claude/plans/F-X341-design.md:102`, `.claude/plans/F-X341-design.md:270`, `crates/rdocx/src/document.rs:19396`, `crates/rdocx/src/document.rs:33923`.

Section ownership and relationship retention remain distinct. Approach 3 names the exact callable `remove_unreferenced_story_relationships(&mut self, &HashSet<String>) -> bool`. It removes an unused relationship only when a referenced relationship still reaches that same part. RL3 retains all referenced relationships, while RL5 protects the sole relationship to another untagged unnamed part. The actual collector includes section-break and final-section header/footer references, including first/even metadata independently of layout activation. Sources: `.claude/plans/F-X341-design.md:104`, `.claude/plans/F-X341-design.md:165`, `crates/rdocx/src/document.rs:54499`, `crates/rdocx/src/document.rs:54532`.

The part-removal contract matches the existing helper's relationship, content-type and identifier retirement. A9 and the HLD amendment explicitly retain images held by the opened package, consistent with actual image cleanup policy. This avoids claiming that unreachable imported image bytes disappear. Sources: `crates/rdocx/src/document.rs:54005`, `crates/rdocx/src/document.rs:46133`, `.claude/plans/F-X341-design.md:164`, `.claude/plans/F-X341-design.md:224`.

The existing Rust legacy, versioned and formatter signatures all reach `render_grammar`. Python's keyword-only optional grammar version selects legacy for `None` and versioned for `1`, and its wrapper stages and publishes the resulting package. No new formatter binding is promised. The scalar count/callback rule excludes invisible removed owners and preserves active named owners. Final publication still follows staged prepare/reopen. Sources: `crates/rdocx/src/document.rs:53330`, `crates/rdocx/src/document.rs:53335`, `crates/rdocx/src/document.rs:53349`, `crates/rdocx-py/src/document.rs:13818`, `crates/rdocx-py/python/rdocx/_rdocx.pyi:1108`, `crates/rdocx/src/template.rs:3226`.

## Consumer, test and evidence closure

A1 to A12 and M1 to M7 discriminate zero/one/many expansion, false/true conditions, default/footer/first/even references, a distinct retained final header, malformed/block-only orphan tags, untagged preservation and under/over-removal of relationships. A11 limits the historical F329 repin to four relationship lists. The existing integration fixture separately observes visible values, callback order, owners, fields, parts and relationship inventories, so changing those lists does not authorize replacing its other assertions. Sources: `.claude/plans/F-X341-design.md:154`, `.claude/plans/F-X341-design.md:167`, `.claude/plans/F-X341-design.md:187`, `crates/rdocx/tests/integration_test.rs:36271`, `crates/rdocx/tests/integration_test.rs:36780`, `crates/rdocx/tests/integration_test.rs:37350`.

The plan retains actual predecessor RED, repaired GREEN, affected F329 controls and current-provider composition as implementation obligations. Installed Python, applicable native/schema evidence, full suites and hash qualification remain in the final union. Historical equal failures, 2541-outcome comparisons and mutant observations do not establish current acceptance. Sources: `.claude/plans/F-X341-design.md:166`, `.claude/plans/F-X341-design.md:210`, `.claude/plans/F-X341-design.md:218`, `.claude/plans/F-X341-design.md:284`, `.claude/plans/F-X341-design.md:306`.

Current shared records show F329 and F331 done, with F341 pending. F333, F353 and F362 remain draft providers with unclosed qualification. The plan explicitly requires approved provider contracts, actual integrated completion, ancestry and a fresh content repin before implementation. Its rejected revision 4 composition remains historical and does not discharge those conditions. Sources: `docs/sprints/CURRENT_SPRINT.md:69`, `docs/sprints/CURRENT_SPRINT.md:71`, `docs/sprints/CURRENT_SPRINT.md:81`, `docs/sprints/BACKLOG.md:923`, `.claude/plans/F-X333-design.md:3`, `.claude/plans/F-X353-design.md:3`, `.claude/plans/F-X362-design.md:3`, `.claude/plans/F-X341-design.md:150`, `.claude/plans/F-X341-design.md:247`.

## Not found

No additional callable-surface contradiction, retained-section ownership gap, consumer omission, test-contract defect or unsupported current-readiness claim was found within this design review. The explicit future implementation and qualification obligations remain open and are not new findings.
