# F-X341, Render templates whose range or condition drops the only section naming a header

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: F-X329
**Test gate**: regression

Revision 3 dependency reconciliation of 2026-11-28 is adopted after independent full contract pass3 and Root approval. Status stays approved at the prepared sprint-final-acceptance checkpoint. Actual claim, scoped implementation and independent working review are complete, while final integrated acceptance remains pending as recorded below. The historical revision 2 of 2026-11-14 continued under `/design F-X341 --draft` for the INT. It folds in the INT's ruling on revision 1: the unused section relationship a single-copy range leaves behind is a finding of this sprint, so this story removes it. Revision 1 is kept as `DESIGN/F-X341-design.rev1.md` (sha256 9bbd0af2), and the INT adopted its Q-F341-1 to Q-F341-4 as recommended. The completed Codex continuation is appended privately as `CONT/`, meaning `DESIGN/codex-r2/`, with original evidence preserved. No canonical write, approval or implementation is performed by this designer. The story is `docs/hld/14-development-backlog.md:9660-9668`, under Q-S961-INT-52, from the F-X329 microscope pass 3 outside findings O1, O2 and O3. `DESIGN/` is `~/rdocx-temp-custody-20261112/s961-f341-design-1/`, `DESIGN/r2/` holds the revision 2 runs, `W329/` is the F-X329 worker's custody folder `~/rdocx-temp-custody-20261112/s961-f329-impl-1/`, read only, and `K/` is `~/rdocx-temp-custody-20261112/s961-f331-f333-design-1/`, the F-X331 and F-X333 runs, read only.

| Finding | Where answered | How |
|---|---|---|
| INT ruling, the unused `rId1` | Approach 3, A12, C10, C11, HLD 04 | After expansion, a header or footer relationship of the main part that no section references is removed when a referenced relationship still reaches its part. A replaced section break leaves such a relationship behind whenever its copies name the same part through fresh ones: a single copy, several copies of a range whose section break only it names, and footers alike (RL1, RL2). A relationship whose part nothing else reaches stays with its part, as revision 1 keeps an untagged unnamed part (RL5, U3). M6 drops the removal and M7 removes every unreferenced relationship, and each is RED on its legs |
| Re-pin | Pins, Design runs | The historical revision 2 runs use 049d7aad, integrating F-X320. The continuation uses canonical 6ed1d078, with the same Native/oxml product pins and current F-X335 HTML/test inputs. Actual whole regression on Base, fix and historical-candidate composition is now complete and equal across all 2541 outcomes. Actual composed M1 to M5 now complete under the coordinated source lease, with semantic RED counts 22, 25, 12, 1 and 1 and an exact restored GREEN |

**Pins, by content.** The historical revision 2 design Base is `sprint/s96.1` at 049d7aad, which integrates F-X320 at 2523a3af and 353320b4 and F-X329 at 615790ca: `crates/rdocx/src/field.rs` 1a57d36f, `template.rs` 614b5f96, `document.rs` 070bdd12 (`DESIGN/r2/logs/base-shas.txt`). Line numbers are at 049d7aad unless they name revision 1's 9eeeec64. This is a historical design Base. F-X331 now has an approved provider contract, while F-X333 revision 4 was rejected for D2 and D3. F-X353 owns the credit-provider repair between F-X331 and F-X333. At claim the implementer re-pins to actual integrated providers and reruns the affected composed legs. No historical candidate establishes implementation readiness.

**Historical design runs.** Three `git archive 049d7aad` exports, each with its own target under `/private/tmp/s961-f341r2-*`: `base`, `fix` (`DESIGN/proto/f341-apply.py`, then `DESIGN/r2/proto/f341r2-apply.py`, then `rustfmt`) and `comp` (F-X331 revision 4 and F-X333 revision 4 by their scripts in `K/r3/proto/` and `K/r4/proto/`, then this story's two scripts). Toolchain 1.97.1, `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, the oracle bin first on `PATH`. The probe is `DESIGN/r2/probes/fx341_probe_r2.rs` (44 legs), compared with `K/probes/legdiff.py`. Prototype files are `DESIGN/r2/proto/fix/` and `comp/`, mutants come from `DESIGN/r2/proto/f341r2-mutants.py`, the chain is `DESIGN/r2/probes/r2_chain.sh`, and every log is under `DESIGN/r2/logs/`. Revision 1's runs at 9eeeec64 stay in `DESIGN/logs/`. Scratch was removed with `rm -r` (`DESIGN/r2/logs/cleanup.txt`). The prototypes are evidence only.

**Outcome.** Every shape renders on the versioned, legacy, formatter and `loop-only` routes. After expansion, a header or footer that the main part relates, that no section names and that holds template syntax is removed with F-X329's removal helper, so no saved part keeps raw template tags. An unnamed part without template syntax is kept with its relationship. A header or footer relationship that no section references is removed when another relationship still reaches its part, so expansion leaves no redundant unreferenced relationship to a part that sections still name.

## Problem

Three shapes from the F-X329 microscope pass 3, measured again at 9eeeec64 (`DESIGN/logs/base-probe.log`). The header paragraph is `{{ title }} hdr`, and `loop_only` empties the final `w:sectPr`, so only the section break in the body names the header.

| ID | Template | Data | Base |
|---|---|---|---|
| O1 | `loop_only`, a `{% for item in items %}` range whose item paragraph is followed by the section break, the tagged paragraph in the default header, footer, first-page header or even-page header | `items: []` on v1, legacy and formatter | `invalid template: template physical owner disappeared during staging`, unchanged, `calls []`, all 12 legs |
| O2 | `loop_only`, `body`, `{% if show %}`, `shown`, the section break paragraph, `{% endif %}` | `show: false`, three routes | same refusal, 3 legs |
| O4 | O1 header, with the final section naming a second tagged header `header9.xml` | `items: []`, three routes | same refusal, 3 legs |
| O5 | O1 with a header holding only `{% if title %}`, `gated`, `{% endif %}` | `items: []`, v1 | same refusal |
| U1 | O1 with an untagged header `plain hdr` | `items: []`, v1 | same refusal |
| O3 | the O1 template without `loop_only` and with every `w:headerReference` removed, the relationship kept | `items: ["one"]`, three routes | renders 1, saves `header1.xml` with `{{ title }} hdr` and `rId1` |
| O6 | O3 with a malformed `{{ title hdr` | `items: ["one"]`, v1 | renders 1, saves the raw text |

The controls render the same on both trees: the final section also naming the header (`items: []`, v1 and formatter, renders 1 with `TITLE hdr`), `show: true` (renders 1), each O1 variant with one item (renders 2), and an untagged header no section names (U3, renders 1, kept).

### Cause

Structural replay runs every program in order, body first (`template.rs:2900-2915`), and only then publishes (`:2937-2970`). The body's publication drops the range, so a zero-item range or a false condition also drops the section break that named the header. The header's own structural edit then calls `canonical_root_base` (`:2421-2452`), whose program inventory comes from the sections (`related_story_sources`, `document.rs:33386`), and the header is no longer in it. That is the refusal at `template.rs:2449`. F-X329 already skips this edit for a header the range copies replaced (`:2938-2952`, `copied_stories`), so this is the same skip with a narrower test than it needs. The two raises in `document.rs:53178` and `:53488` are not reached by any shape here: mutant M1 restores the `copied_stories` test, and the O1 legs refuse again at `template.rs:2449`.

O3 has the converse cause. A part no section names is never a template program, so nothing renders it, and F-X329's removal (`template.rs:3116-3130`) considers only replaced parts and copies.

## Decision, render or remove

The INT asked for a recommendation on whether an unnamed related header is rendered or removed. **Recommendation: remove it when it holds template syntax, keep it unchanged otherwise. Adopted.**

- No section names it, so Word never shows it. Rendering would spend scalar work, formatter callbacks and the returned count on text no reader sees. `render_template_with_formatter` promises one callback per scalar occurrence in final physical order, and an unnamed part has no position in that order.
- F-X329 already removes a replaced part and an unnamed copy for this reason (`template.rs:3116-3130`, HLD 04). One rule for every unnamed tagged part is simpler than two.
- Rendering would make an unnamed part a template owner. The owner inventory comes from the sections and is read by every structural and formatter phase, so that is a wider change than the story needs.
- An untagged unnamed part carries no raw tag, so removing it would change packages for nothing. The Base already saves such parts, Word tolerates them, and the story asks only that no saved part keeps raw tags.

## Spec reference

`docs/hld/10-bindings-spec.md:2913-2945`, the template paragraph. `docs/hld/04-opc-and-packaging.md:2210-2225`, the versioned template expansion paragraph and F-X329's removal sentence.

## Approach

Three edits in `crates/rdocx/src/template.rs` and two methods in `crates/rdocx/src/document.rs`, about 120 lines (`DESIGN/r2/proto/f341r2-*.diff`).

### 1. Skip publishing any header or footer that lost its owner

In the publication loop (`template.rs:2937-2952`), the skip test becomes "a header or footer that the current inventory no longer lists", in place of "a copied story the inventory no longer lists":

```rust
// A header or footer that no section names any more has no owner to
// publish into: the range copies replaced it, or a zero-item range or
// a false condition dropped the only section break naming it.
if is_story(source.story.kind())
    && !candidate
        .template_programs_scoped(..)?
        .iter()
        .any(|program| key(program) == key(&source))
{
    bindings.remove(&key(&source));
    changed = true;
    continue;
}
```

`is_story` is the existing closure for header and footer kinds. A body, cell, note or text box owner keeps the existing refusal, because only a section break can stop naming a story.

### 2. Remove every unnamed tagged header or footer after expansion

Beside F-X329's `unnamed` list (`template.rs:3116-3127`), every header or footer part that the main part relates and that `named` does not hold is checked for template syntax and, if it holds any, joins the list. `remove_unnamed_template_story` then removes it with its relationships and any image no remaining relationship reaches, as for a replaced part.

```rust
// A header or footer that the main part relates but no section names is
// never shown. If it holds template syntax its tags would be saved raw,
// so remove it too. An unnamed part without template syntax is kept.
let named_parts = named.iter().map(|(_, part)| part.clone()).collect::<HashSet<_>>();
for (part, stories) in candidate.unnamed_template_story_programs(&named_parts)? {
    if stories.iter().any(|story| {
        parse_program(story, versioned, false, &mut None)
            .map_or(true, |parsed| holds_template_syntax(&parsed))
    }) {
        unnamed.push(part);
    }
}
```

`holds_template_syntax` is a private function beside `holds_scalar_beside_field`. It is true when the program, at any depth, holds a scalar token or a block that is not a plain item. A part whose tags do not parse, such as `{{ title hdr`, counts as holding template syntax, since the author wrote a tag there. The new method `Document::unnamed_template_story_programs(&self, named: &HashSet<String>)` walks the main part's internal header and footer relationships once per part and prepares each unnamed part's programs with `prepare_template_source_programs`. A part whose programs cannot be prepared is left out, and so kept unchanged, as on the Base. The removal helper's doc comment names the new case.

### 3. Remove a relationship no section references while another reaches its part

Each copy of a range receives fresh relationship identities, so a copied section break names its header and footer through new relationships. The section break the range replaced held the old ones, and when the copies name the same parts, a shared header or one F-X331 keeps for the first copy, the old relationships stay in `document.xml.rels` with nothing referencing them (`rId1` and `rId2` both to `header1.xml` with one section). Right after `named` is computed from the expanded inventory, `render_grammar` reads the section references with `header_footer_rel_ids`, made `pub(crate)`, and after the unnamed removal it calls:

```rust
/// Remove each header or footer relationship of the main part that no
/// section references, given as `referenced`, when a referenced one still
/// reaches its part. A relationship whose part nothing else reaches stays
/// with its part. Returns whether any was removed.
pub(crate) fn remove_unreferenced_story_relationships(
    &mut self,
    referenced: &HashSet<String>,
) -> bool
```

It keeps the main part's internal header and footer relationships that a section references, collects the parts they reach, removes every other header or footer relationship whose part is among them, and retires the removed ids as `remove_unnamed_template_story` does. The references are read with the same model state the expanded inventory was read from, before the format pass. A relationship to a part no referenced relationship reaches is left alone: an untagged unnamed part keeps its relationship (U3, RL5), and a tagged one was already removed with its relationships by Approach 2. The rule needs no copy record, so it also removes a second, unreferenced relationship to a named header in a template without a range (RL4), the same unused relationship in a different place.

### What does not change

The shared-header rule, copies, renames and identities of F-X329. A render that refuses still refuses before any publication or callback. Body, cell, note and text box owners keep `template physical owner disappeared during staging`. Mail merge does not use this path.

### Semver

Patch-level behavior repair with no public signature changes. Templates that refused now render. A tagged related part that no section names is removed instead of saved raw. An unreferenced main-part header or footer relationship is removed when a referenced relationship reaches the same part, including templates the Base already rendered. The last rule changes package bytes, with A12 and the four A11 F-X329 rows pinning the changes.

## Consumer map

| Consumer | Effect |
|---|---|
| `Document::render_template_versioned`, `render_template`, `render_template_with_formatter` (`document.rs:52812-52838`), including loop-only final sections | the three refusal shapes render, unnamed tagged parts are removed, and unused relationships to still-referenced story parts are retired |
| Python `render_template` | same, through the same Rust path |
| `remove_unnamed_template_story` (F-X329) | one more caller list, unchanged behaviour |
| WASM, CLI | no template surface |
| F-X331, F-X353, F-X333, F-X339 | share template expansion and copied-story identity behavior. The composed A11 rows pin relationship changes separately from unchanged scalar values |

## Behavior contracts and evidence

| Contract | Evidence |
|---|---|
| A dropped tagged header or footer renders and is removed, on three routes and for each story type | A1, `fix-probe.log` |
| An unnamed tagged part is removed, an untagged one kept | A5, A8 |
| A part still named is never removed | A3, A6, A9 controls |
| Existing rendered values stay unchanged. Package relationships change under the A12 rule even without an unnamed tagged part | A10 observed integration outcomes, A11 four re-pins, A12 exact relationship lists. Current continuation regression outcomes agree across all three trees, with their actual source and profile identities below |

## Dependency readiness

F-X329 is the formal dependency and is integrated at 615790ca. F-X331's first-copy behavior is also actual current integration context, with product commit71b2cb7d and LOCAL checkpoint891151da. Both are ancestors of inspected canonical f23efab2eb1dfe826998661adba205e37469576e. The current three F341 mechanisms consume existing Native template and package callables, not an unavailable F353 or F333 method, signature or credit operand. Their historical proposed ordering was a composition schedule, not a missing callable needed to implement these three rules. Revision 3 corrects that readiness classification after independent review, without changing the formal dependency header or completing any provider.

F353 and F333 remain unfinished. The rejected F333 revision 4 candidate remains rejected, including its D2/D3 findings. Historical prototype application and equal regression outcomes do not approve or implement that provider. F341 must preserve the current actual refusal/error behavior outside its own orphan/relationship domain. Its current scoped gate uses real integrated F329/F331 and fresh content pins. A11's future F331/F333 and F339 composition remains mandatory before claiming that composition or final sprint acceptance. This is not a provider-gate waiver or a claim that their work is unnecessary. Detailed current callability and retained obligations are specified in the revision 3 section below.

## Acceptance criteria

Each criterion names its leg in `DESIGN/r2/probes/fx341_probe_r2.rs`. "Removed" means the part, its main-part relationship and its content type override are gone and the document reopens.

- **A1**: O1 for the default header, footer, first-page header and even-page header, `loop_only`, `items: []`, on v1, legacy and formatter, renders 0 with `calls []`. The tagged story is removed. The untagged default header beside the footer, first and even stories (`HDRSEED`) is kept with its relationship. Base: the internal refusal on all 12 legs.
- **A2**: each O1 variant with `items: ["one"]` renders 2, as the Base does, and keeps only the relationships its sections reference: the header variant one header relationship where the Base kept two, and the footer variant one header and one footer relationship where the Base kept two of each (A12).
- **A3**: O1 control, the final section also naming the header, renders 1 with `TITLE hdr` on v1 and formatter, the formatter called once for the header. Same as the Base.
- **A4**: O2, `show: false`, renders 0 on three routes and removes the header. `show: true` renders 1 with `TITLE hdr`, the same as the Base.
- **A5**: O3, an unnamed tagged header, renders 1 on three routes with the header and `rId1` removed. Base: the raw header kept.
- **A6**: O4 renders 1 on three routes. The range's header is removed, and `header9.xml`, named by the final section, renders `final TITLE`.
- **A7**: O5, a dropped header holding only block markers, renders 0 and is removed. O6, an unnamed malformed header, renders 1 and is removed.
- **A8**: U1, an untagged dropped header, renders 0 and keeps `header1.xml` (`plain hdr`) and its relationship. U3, an untagged unnamed header, renders 1 and keeps it, the same as the Base.
- **A9**: O7, a dropped tagged header holding a picture, renders 0 and removes the header and its relationships. Its image `/word/media/image1.png` stays as an unreferenced part, because F-X329's helper keeps every part the opened package held (`remove_unreachable_image_parts`, `document.rs:45641`, Q-F341-4). With one item, the header is copied and named and the image stays reachable.
- **A12**: relationships after expansion, v1 unless stated. RL1, a `loop-only` range over an untagged header, renders 1 and 2 with one and two header relationships, one per section, where the Base kept one more. RL2, a header and a tagged footer, two copies, on v1, legacy and formatter, renders 3 with four relationships where the Base kept six. RL3, the final section also naming the header, keeps its three referenced relationships, as the Base does. RL4, a template without a range holding a second, unreferenced relationship to its named header, renders 2 and keeps one relationship. RL5, an untagged `header9.xml` the main part relates but no section names, beside a named header, keeps its relationship and part, as the Base does. Every leg reopens and every section reference resolves.
- **A10**: on the standalone revision 2 prototype at 049d7aad, F-X329's `template_range_copies_get_their_own_header_and_references` passes unchanged. The lib template filter, strict clippy and fmt pass, and the hash harness reports 49 entries match (`DESIGN/r2/logs/fix-*`). The historical whole integration outcomes equal Base: 591 passed, 2 failed and 8 ignored, with the same two export-environment failures. This is equal-failure historical evidence, not a passing whole integration gate. The original interrupted regression attempts remain partial. The continuation at 6ed1d078 now actually runs Base and fix: both exit 0, 2534 passed and 7 ignored, all 2541 named outcomes and ignore reasons equal. The Native/oxml product sources remain exactly pinned to revision 2, while the current F-X335 HTML dependency and test additions are included.
- **A11**: on the historical F-X331 revision 4 plus rejected F-X333 revision 4 candidate plus this story, all 44 probe legs equal standalone (`DESIGN/r2/logs/comp-probe.log`). The historical whole integration outcomes are 590 passed, 3 failed and 8 ignored. They have the known extra F-X329 test failure against its original expected vector. F-X331's separately owned 44-row expectation change is not counted as F-X341 output. Relative to the same historical provider candidate without F-X341, this story changes only four document relationship lists: P14 text loop-only, A4 nested ranges, A4 superseded footer scalar loop-only, and A4 superseded footer scalar nested. Re-pin only those relationship lists to the A12 rule, preserving all scalar, owner, field and package assertions. M6 and M7 have the same kill sets on the composed tree. The new continuation also runs the historical candidate at 6ed1d078: actual regression exit 0, 2534 passed and 7 ignored, all 2541 outcomes equal to Base and fix. Its fresh 44 probe records equal fix and historical revision 2, and its 70-row F-X329 actual vector is identical to the retained vector, preserving exactly the four relationship-only changes. Actual composed M1 to M5 now complete on that current historical candidate, with 22, 25, 12, 1 and 1 changed records, matching the standalone revision 2 invariants. The restored probe exits 0 with zero changed records and all 4959 original inputs restored. Revision 1's successful composed binaries and 102-leg F-X331/F-X333 comparison are historical evidence, not passes on revision 2. Rerun the affected F-X331/F-X333 probe on the final integrated providers before claiming composition. F-X339's earlier composition used revision 1 and needs a revision 2 applicability check.

## Test matrix

Probe legs, standalone (`fix`) and composed (`comp`), 44 legs, equal on every leg (`DESIGN/r2/logs/fix-probe.log`, `comp-probe.log`). RED is the Base at 049d7aad, which differs on 36.

| Leg group | Routes | Base | Fix |
|---|---|---|---|
| O1 header, footer, first, even, `items: []` | v1, legacy, formatter | refuse | render 0, removed |
| O1 each, `items: ["one"]` | v1 | render 2 | same |
| O1 control | v1, formatter | render 1 | same |
| O2 false, O2 true | three, v1 | refuse, render 1 | render 0 removed, render 1 |
| O3 | three | render 1, raw kept | render 1, removed |
| O4 | three | refuse | render 1, `final TITLE` kept |
| O5, O6 | v1 | refuse, raw kept | removed |
| U1, U3 | v1 | refuse, kept | kept |
| O7 picture, `[]` and `["one"]` | v1 | refuse, render 2 | header removed and image kept unreferenced, render 2 |
| RL1, RL2, RL4 | v1, RL2 three | unreferenced relationships kept | removed |
| RL3, RL5 | v1 | kept | same |

Mutants, each a single edit of the prototype, measured on `fix` at 049d7aad (`DESIGN/r2/logs/fix-mutant-*.log`):

| Mutant | Edit | Legs killed |
|---|---|---|
| M1 | skip test back to `copied_stories` only | 22: O1 times 12, O2 times 3, O4 times 3, O5, O7 and its media line, U1 |
| M2 | no unnamed pass | 25: O1 times 12, O2 times 3, O3 times 3, O4 times 3, O5, O6, O7 and its media line |
| M3 | remove every unnamed part, tagged or not | 12: O1 footer, first, even times 3, RL5, U1, U3 |
| M4 | block markers do not count as syntax | 1: O5 |
| M5 | an unparsable part counts as untagged | 1: O6 |
| M6 | no relationship removal | 10: O1 times 4 with one item, RL1 times 2, RL2 times 3, RL4 |
| M7 | remove every unreferenced relationship once any is referenced | 1: RL5, whose part loses its only relationship |

On the historical `comp` candidate over F-X331 revision 4 and rejected F-X333 revision 4, M6 and M7 kill the same legs (`DESIGN/r2/logs/comp-mutant-*.log`). Revision 1 measured M1 to M5 on `comp` with the same kill sets as on `fix`. Those observations remain historical, and source similarity alone does not establish the missing actual revision 2 composed outcomes.

## Rejected alternatives

- **Render an unnamed tagged part.** It costs callbacks and count on invisible text and makes unnamed parts template owners (Decision).
- **Remove every unnamed part.** M3 shows it changes untagged packages the Base saves, for no gain.
- **Keep refusing, with a clearer message.** The story requires these templates to render.
- **Re-add a reference to the dropped header elsewhere.** No section remains whose header it could become without changing the author's section layout.

## Test plan

Add one top-level `#[test]` beside F-X329's existing test in `crates/rdocx/tests/integration_test.rs`, with no new file or binary. `template_ranges_and_conditions_that_drop_a_header_render` carries A1 to A9 and A12 using the probe helpers, and pins each outcome, part list, section references, relationship list and reopen. Compare expected rows with `DESIGN/r2/logs/fix-probe.log`. Observe genuine RED on the actual current integrated F329/F331 tree before implementation. Preserve every A1 to A12 criterion and all 44 shapes. Future F333 composition remains the separate mandatory A11/final-union obligation, not a substituted current provider execution.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Design continuation, observed | regression | Whole current-source regression binaries on Base, fix and historical candidate, per-test comparison | Actual exits all 0, 2534 passed and 7 ignored per tree. All 2541 named outcomes and ignore reasons equal, with identical TEST profile 6149052263147086101, features and rustflags. Source guards authenticate 4959 files per tree. The old interrupted attempts remain partial |
| Design continuation, observed | regression | M1 to M5 on the current historical candidate | Actual Rust probe exits all 0, with asserted semantic RED sets 22, 25, 12, 1 and 1. Each differs only by its named template edit. Final restored probe exits 0 with no differences and complete 4959-input restoration. This qualifies that candidate, never the future actual providers |
| Local scoped | regression | New test, affected F-X329 rows, 44-leg probe and seven mutants | A1 to A12, actual predecessor RED and repaired GREEN |
| Local scoped | risk rider | fmt, strict changed-crate clippy, prose and adapter checks | Scope and style gates |
| Final sprint union | regression and risk rider | Full workspace suites, installed Python template consumers, applicable schema/native evidence and hash harness | Final composition with all integrated providers, 49 unchanged harness entries |

The test gate is regression. Broad design observations do not replace the final union, and whole binaries and external oracles are not repeated per implementation worker.

## HLD impact

- `docs/hld/04-opc-and-packaging.md`, the versioned template expansion paragraph: F-X329's sentence "After expansion, every header or footer that the range copies replaced, and every copy such as the outer copy of a nested range, is removed once no section names it, with its relationships and any image that no remaining relationship reaches. So neither a replaced template part nor a copy keeps raw template tags in the saved package." becomes "After expansion, every header or footer that the range copies replaced, every copy such as the outer copy of a nested range, and every other header or footer that holds template syntax, is removed once no section names it, with its relationships and any image added during the render that no remaining relationship reaches. An image the opened package held is kept, as every removal through this helper keeps it. So no saved header or footer keeps raw template tags. An unnamed part without template syntax is kept unchanged. A header or footer relationship of the main part that no section references after expansion is removed when another relationship still reaches its part."
- `docs/hld/10-bindings-spec.md`, the template paragraph, before "One row loop may own several adjacent template rows.": "A range with no items or a false condition may drop the only section break naming a header or footer. The render still succeeds, and that part, like any header or footer no section names, is removed after expansion when it holds template syntax."
- `docs/hld/14-development-backlog.md`: none.

## Risk routing

| Risk | Control |
|---|---|
| A named part removed | `named` is the expanded inventory from every section reference, the same set F-X329 uses. A3, A6 and A9 keep named parts |
| A user's untagged unnamed part removed | only parts holding template syntax join the list. A8, M3 |
| A tag-like literal that is not a tag | the template grammar already treats it as a tag in a named part, so the rule is the same |
| Interaction with copied headers | the unnamed pass runs after F-X329's list and deduplicates. A11 pins the four changed relationship rows, preserving visible content and every referenced part |
| Relationship retirement | A12 keeps referenced relationships and a sole unreferenced relationship to another part. M6 and M7 reject under-removal and over-removal |
| Parser or serializer | Read HLD 04 packaging and HLD 06 preservation discipline. The relationship-removal path preserves referenced targets, retained producer payloads and existing schema order. A1 to A12 pin part inventories, references and reopen. Keep applicable XML/schema and native validation in the final integrated union, with no local oracle claim |
| Shared semantic behavior with multiple consumers | Read differential-testing composition guidance. Compare versioned, legacy and formatter routes on the same inputs, including callback count, live staged atomicity, serialization and reopen. Python reaches the same Rust API, but actual installed Python qualification remains due in the final integrated union |
| Grammar, scope and empty collection | Zero-item versus one/many copies, false/true conditions, all four header/footer kinds, unnamed tagged/untagged/malformed parts and final-section controls are the bounded A1 to A12 matrix. M1 to M7 reject the named plausible wrong rules. No public API, binding signature, module or feature flag is introduced |

## Hash harness

`python3 scripts/hash_harness.py --check` reports 49 entries match on revision 2 `fix` and `comp` (`DESIGN/r2/logs/fix-hash-harness.log`, `comp-hash-harness.log`). No sample renders a template. The baseline is never re-recorded.

## Implementation checklist

- [x] Re-pin actual integrated F329/F331 by content and ancestry, prepare the complete existing42-render plus2-media carrier and observe genuine current product RED after admitted constructors. Historical oracle/setup errors are retained separately.
- [x] Generalise the publication skip (Approach 1).
- [x] Add `holds_template_syntax`, `Document::unnamed_template_story_programs` and the unnamed pass (Approach 2), update the removal doc comment.
- [x] Retire unreferenced relationships only when a referenced relationship still reaches the same story part (Approach 3).
- [x] Add the top-level test in the existing integration entrypoint and re-pin only the four A11 relationship suffixes. Independently reviewed numeric-id and test API corrections retain all earlier failed epochs.
- [x] HLD 04 and HLD 10 current-intent sentences as above.
- [x] Actual local44-record GREEN, seven meaningful sensitivity sets and exact restored GREEN, scoped strict Clippy, fmt, prose, adapters and diff checks. F329's current full aggregate retains the sole Q865 failure, explicitly carried below.
- [x] Independent full working review0 defects,0 smells,0 nitpicks and the authorized feature-local behavior commit preparation.
- [ ] Qualify the actual original F329 whole aggregate under the explicitly adopted F395 six-family current-epoch output disposition, preserving historical13b evidence and all49 harness baselines.
- [ ] Qualify future actual F353/F333/F339 composition under A11 and final acceptance without pretending unfinished providers are done.
- [ ] Final installed Python template consumers, applicable native Word/schema and complete integrated workspace/union verification and sprint review.
- [ ] Final unchanged49-entry deterministic hash qualification. No baseline rerecord.

## Contract closure

At completion the implementer confirms each A-ID against the implemented tree, the two HLD sentences verbatim, the mutant kill sets on the implemented code, and the hash harness unchanged.

## Findings outside scope

- **An unreachable input image is kept by F-X329's removal helper.** F-X329's HLD 04 sentence promises removal of any image no remaining relationship reaches, but `remove_unreachable_image_parts` skips every part the opened package held. No F-X329 leg showed it, because its copies still reach the shared image. O7 shows it. Answered by Q-F341-4 in this plan's HLD 04 edit.

## Open questions

| ID | Question | Recommendation |
|---|---|---|
| Q-F341-1 | Render or remove a related header or footer that no section names? | Remove it when it holds template syntax, keep it otherwise (Decision). Adopted |
| Q-F341-2 | Does the rule also cover a tagged part that the template related but never named, O3, rather than only parts a range or condition dropped? | Yes. The part is never shown either way, and keeping it contradicts the HLD 04 closing clause. Adopted |
| Q-F341-3 | A part whose tags do not parse is removed, a part whose programs cannot be prepared is kept. Is that split right? | Yes. Unparsable tags are still tags the author wrote. A preparation failure means the part cannot be read as a story, so it stays as the Base saves it. Adopted |
| Q-F341-4 | F-X329's HLD 04 sentence says any image that no remaining relationship reaches is removed, but the helper keeps an image the opened package held, so O7 leaves one unreferenced. Fix the helper or the sentence? | The sentence, in the HLD 04 edit above. Keeping input parts is the helper's policy for every caller, an unreferenced image part is valid and Word ignores it, and changing the policy reaches past template rendering. Adopted |

## Codex continuation, 2026-11-14

The custody HANDOVER.md and revision 2 prototype were read first. The canonical untracked draft at continuation is `aec71446`, with its prior prose reconciliation preserved in this private successor. New exports use canonical `6ed1d078`, after F-X335 source integration. Against `049d7aad`, the only crate changes are `rdocx-html/src/lib.rs`, `rdocx-html/src/markdown.rs` and `rdocx/tests/regression_test.rs`. Native and oxml product pins used by F-X341 are unchanged. The regression entrypoint has 597 additions and one changed line, so the original interrupted whole result cannot qualify current tests. The new Base, fix and historical-candidate composition runs therefore use current canonical test and dependency sources, retaining exact revision 2 overlay files. No stale whole-composition credit is inferred. All three new regression runs now actually complete with exit 0 and equal outcomes. Composed M1 to M5 are now actually executed and restored under the granted INT source window. The plan stays draft and requires independent contract review.


### Evidence execution boundary

Fresh exports are `/private/tmp/s961-f341-codex-design/base`, `fix` and `comp`, each with a separate exclusive target. All 4959 files per export are hashed before Cargo, including the retained 44-leg scratch probe. The driver asserts the absolute working directory, explicit manifest path, workspace and target metadata before launching Cargo. Toolchain 1.97.1 is first on PATH, followed by the pinned oracle bin. Cargo uses `--locked --offline --jobs 2`, `RUST_MIN_STACK=8388608`, the exact pinned Python interpreter and TEST/DEV opt-level 1 from the initial launch. This is semantic evidence, with no timing/RSS, default-profile equivalence, native-application or final union claim. At most two design Cargo children run concurrently.

Source setup is complete and frozen before the initial Cargo launch. Composed M1 to M5 actually run sequentially in the composed export and its own target during the INT source lease, with complete hash-checked restoration. No additional target is built. Five extra source-only mutant exports were created before the INT selected this smaller build schedule. They have no targets and are not used as test evidence.

`CONT/HISTORICAL-APPLICABILITY.json` authenticates the five exact composed product source identities against revision 2 custody and reconstructs M6 and M7 in memory to prove their retained source hashes. Each retained log has 44 legs and an actual passing one-test harness. M6 changes exactly 10 legs and M7 changes exactly RL5. These remain historical focused observations on `049d7aad`, not new current-profile runs or proof that the rejected F-X333 credit provider is repaired. The current bounded probe and regression executions qualify their own actual source/input/configuration identities separately.


The historical F-X329 vectors were independently parsed against the preceding F-X331/F-X333 revision 4 candidate (`CONT/HISTORICAL-FX329-FOUR-ROWS.json`). Of 70 rows, exactly the four A11 names differ. In each changed row, the entire prefix before `document rels` is byte-identical, including scalars, owner/field observations, callback state and package parts. Retired target multiplicities are one `header1.xml` for P14 text loop-only, one `header1.xml` for nested ranges, one each of `header1.xml` and `footer1.xml` for superseded footer loop-only, and two each for superseded footer nested. This is the F-X341 delta over that historical candidate, separate from F-X331's own 44-row expectation change and from future provider requalification.


The current-source Base and fix whole `regression_test` runs now actually exit 0, each with 2534 passed and 7 ignored. All 2541 named outcomes and every ignore reason are equal (`CONT/BASE-FIX-COMPARISON.json`). The new Base and fix focused probes also actually exit 0. Their emitted records exactly equal the original revision 2 records: 43 on Base and 44 on fix, including the conditional media companion record on the successful route. These emitted records are observations within one runner test, not 44 test functions. The fix F-X329 control actually passes unchanged. The current historical-candidate composition has also actually completed. All three complete regression vectors are identical. This is bounded candidate evidence and does not infer any missing M1 to M5 result or provider repair.


The final three-way receipt is `CONT/THREE-WAY-COMPARISON.json`. It authenticates all 2541 named outcomes and ignore reasons, actual child exits 0 on each tree, matching TEST fingerprint selectors and final complete source guards. Base artifact `beca0490`, fix `48838153`, candidate `41d2cc64` have full hashes in their receipts. The fixed and candidate probes both emit exactly 44 equal records. The focused F-X329 test actually passes on fix and fails on the candidate's original expected vector, whose complete 70-row actual vector exactly equals the historical r2 candidate. This preserves the separately authenticated four relationship-only F-X341 changes and does not broaden their re-pin list.

The initial orchestration uses exact pinned PYO3_PYTHON, but its generic PATH selects Python 3.9.6. This is disclosed rather than described as full pinned-Python execution. The regression's only generic-Python helper is ignored, and the focused F-X341/F-X329 probes do not launch Python. The actual active regression/probe results therefore require no replay for that caller selection. The actual mutant runner explicitly selects generic Python 3.12.13. Installed binding and external oracle qualification remains final integrated debt.


### Actual composed M1 to M5 completion

After the INT froze F-X337 source work, it granted the second source-writing slot. The five negative controls execute sequentially in the same existing composed tree and target, never in the extra source-only exports. Every step authenticates the absolute working directory, explicit manifest, Cargo workspace/target association, exact toolchain/flags/profile and all 4959 inputs with only its named template variant allowed. Generic Python selection is explicitly corrected to pinned 3.12.13 for this run.

The actual one-test Rust runner exits 0 for M1 to M5, but their observed outputs differ from the repaired candidate in exactly 22, 25, 12, 1 and 1 records. The controller asserts those sets as semantic RED rather than calling the catch-and-report runner status a product pass. Each record carries its exact source hash, log, artifact and TEST fingerprint in `CONT/comp-mutant-logs/`. The independent original M6/M7 observations retain their source-authenticated historical provenance and their 10/1 kill sets. They are not relabelled as new executions.

The original template is then restored. A new actual fixed probe exits 0 with all 44 records equal to its pre-mutation baseline, and the full 4959-input manifest matches again. No candidate correction was required. `CONT/comp-mutant-logs/SUMMARY.json` records all actual counts and the final restore. The source-writing slot is handed back to the INT before prose/custody completion.

This completes the interrupted design evidence requested by the handover. The plan remains an unapproved candidate. F-X331, F-X353 and F-X333 provider approval, actual integration/ancestry, fresh claim-Base composition and the named final binding/oracle union remain due. The rejected F-X333 revision 4 candidate remains rejected, and none of these successful F-X341 observations repairs D2, D3 or any open F-X353 provider invariant.


## Revision 3, current-source dependency causality, 2026-11-28

This is the approved design readiness revision, not a source patch, an actual test result or a dependency completion. Earlier continuation statements that F331, F353 and F333 must all land before F341 are preserved as historical scheduling statements and superseded prospectively only by independently adopted revision 3. All A1 to A12, 44 shapes, seven named fault policies, HLD impact and final riders are retained. No smaller T0-only story shadows or drops the rest of F341.

### Current callable closure

Inspected canonical f23efab2eb1dfe826998661adba205e37469576e. Current Native template.rs is c7f44c27849190f0c1eb5774b01c2fc246eed43030f09e8fbfb8ec370f532509, document.rs is eeded92c512b3d46e8a83be80053fe09b310d21eb3693b4d351ed5c696dafa3c, field.rs is 18dbb9201e2f4c4edaa155dee64a9a32cc3db5d4a94a697e8a493011548f5491 and the existing integration entrypoint is cc3c5c90d367ce8c187e6b04de6c87faa8df515ac7eb55b3fcaee49979977adb. These are inspection pins, not a future claim Base. Re-pin after any intervening source integration.

| F341 mechanism | Actual current callables and operands | Provider causality |
|---|---|---|
| Skip vanished header/footer publication | template.rs:3035 tests copied_stories, :3050 calls canonical_root_base, whose actual program inventory and owner matching are at :2444. Widen only the header/footer vanished-inventory condition, preserving other owner errors and existing publication frames | No F333/F353 API. It consumes the current candidate, actual story identity and current inventory already used by F329 |
| Remove every unnamed tagged header/footer | template.rs:3232 has the actual existing copy-based removal list. document.rs:20657 prepares ordinary StorySource programs through the existing parser, :35992 resolves current related story bytes and :56147 removes an unnamed story with relationship/identifier/content-type retirement | The new discovery helper remains inside document.rs and uses actual package relationships plus the existing ordinary preparer. It neither enrolls an owner for scoped execution nor obtains additional copy credit |
| Retire redundant unreferenced relationships | document.rs:56641 collects references from paragraph sections and the final body section. document.rs:57012 resolves actual internal header/footer targets. The existing :56147 removal helper shows actual identifier retirement and target resolution | Cleanup uses actual expanded references and same-target membership. It does not invoke the Field-copy importer or require a proposed credit-provider operand |

The extra ordinary orphan scan is real work: inspect each distinct unnamed related part once, prepare its actual owner/program inventory and inspect grammar recursively. It creates temporary collections and may copy program ranges through the existing ordinary preparer. It does not grant Source work, invent a source companion, change the scoped parser, replay a template owner, add a quota or certify a future credit provider. Preserve Q-F341-3: preparation failure retains that part unchanged, while successfully prepared malformed template syntax counts as syntax for removal. Do not extend this fallback to errors from earlier required rendering or package preparation.

Keep the current actual reader, operation, error and callback order for surviving owners. Only a header/footer absent from the real expanded inventory is skipped. Body, cell, note and text-box owner disappearance retains its error. Discovery/removal remains staged on the candidate, after expansion and before final prepare/reopen/commit at template.rs:3253. A9 continues to preserve input image parts under the existing helper policy. Relationship retirement never removes a referenced relationship or the sole unreferenced relationship to a different untagged part.

### Current evidence and regression carrier

The F378 worker's separately retained B-note attempt841ac727 records a real public zero-item legacy render failure with the exact vanished-owner message. Its source/graph and full32 result remain F378-owned evidence, not current canonical RED or F341 acceptance. It corroborates the same O1 domain, without supplying a source patch or closing F378. Preserve its failed input and do not replace it with a final-section-survival control.

Implement the whole F341 regression in the existing integration_test.rs beside template_range_copies_get_their_own_header_and_references at current line36442. Use normal admitted packages and actual public legacy/versioned/formatter methods. Retain all 44 shapes and A1 to A12 with independent literal counts, callback locations/order, physical qualified section references, part/relationship inventories and reopen. The historical probe is fixture documentation, not an executable substitute or current oracle. Public OLD admission must precede semantic RED. A constructor refusal, compiler failure or aggregate catch-and-report exit cannot establish the intended failure.

Capture the current existing F329 control vector before any repair. Preserve its genuine current refusals outside F341 and all content/owner/Field assertions. Re-pin only relationship lists that actually change under A12, using the four historical A11 rows as a bounded review list rather than forcing stale expected values into current tests. Retain the future affected F331/F333 and F339 composition requirement until their actual approved implementations are integrated. A future provider change must rerun only the newly affected composition, not relabel historical candidates as actual providers.

The current implementation gate remains regression plus scoped verification and a clean independent microscope. Require meaningful M1 to M7 semantic sensitivity and exact restoration on current code. Actual claim and source ownership must precede implementation. Current RED, source changes and scoped checks remain unperformed by this design revision. No code is prepared by this revision.

### Preserved final obligations and review disposition

No criterion is waived or split away. Final integrated workspace, installed Python, applicable Word/schema, deterministic seven-sample/49-entry hash qualification, F333/F339 composition, actual HLD reconciliation, SemVer and sprint verification remain due. Historical equal failures, successful candidate runs and current static callability are separately labeled. Baselines must not be rerecorded to hide this behavior change. Every intentional delta remains a separately labeled and reviewed behavior commit.

The proposed readiness result is that unavailable F353/F333 implementation is not a callable prerequisite for the three bounded F341 mechanisms on current integrated F329/F331. This is an amendment requiring a different independent reviewer, not author self-approval. If that reviewer identifies an actual missing consumer operand or a required current shape that cannot be admitted without those providers, retain the specific blocker and return this whole contract to design. Do not delete the shape or invent a LOCAL exception to proceed.


## INT approval of revision 3

Root adopts independent full current contract pass3, SHA9e468951f37c9730f570242e03f97325dc2230cd5b6cc1f31e840e8951a1c36e, with zero defects, smells and nitpicks. All current cleanup callables exist against integrated F329/F331. Their actual ancestry is verified, no F353/F333 callable prerequisite is invented and all future composition remains required. The whole343-line reviewed draft and unchanged A1-A12/44-shape contract are approved under the standing INT ruling. Historical candidate/prototype successes and their rejected-provider limits remain historical. No new runtime, provider completion, Source allowance or final acceptance follows. Proceed only through normal claim, current admitted OLD RED, bounded implementation, M1-M7 restoration, HLD/scoped checks, actual independent microscope and reviewed preparation.

## Prepared sprint-final-acceptance checkpoint, 2026-11-28

This is implementation preparation at actual claimed Base0c686cb16d8ff5d3945b3252e9baf76b5fa1d2c4, work/f-x341-codex, wave39, Ownercodex. Canonical approved contract f5b0b681, current complete-feature command and workflow were reconciled before these local checkbox and current-fact updates. The approved production scope, A1 to A12 and M1 to M7 contracts are unchanged. The plan remains approved and formal shared rows stay in-progress. This is neither a new LOCAL provider exception nor final delivery completion.

Current F329 and F331 are actual integrated ancestors. The implementation consumes their existing callables only. F353/F333 remain unfinished future composition inputs, rejected historical candidates remain rejected and A11/F339 qualification is still due. Source/contract identity and all earlier actual setup/oracle failures remain in the worker evidence and progress record, without rewriting their recorded outcomes.

| Contract | Actual local observation | Final limitation |
|---|---|---|
| A1 to A8 | Admitted zero/one-item and false/true, final-owner and unnamed tagged/untagged/malformed/block-only cases pass across their specified public routes | Native/installed final union remains due |
| A9 | Two actual media observations pass, exact input image bytes retained, zero-header image unreferenced and copied-header image reachable | Existing input-image preservation policy is unchanged |
| A12 | Full qualified physical section/reference and exact relationship lists pass, including one/many copies, retained final references, no-range duplicate and independent spare | Future composed provider applicability remains due |
| A10 | Strict scoped rdocx all-targets/all-features Clippy and static gates pass, existing F329 gives69 equal rows plus Q865 | Full current F329 aggregate is FAILED101, expected13b1e535 versus actual9e78bd05, F355-owned |
| A11 | Exactly four approved current F329 relationship suffixes repinned with all earlier content/owner/Field/callback/part prefixes unchanged | Actual future F353/F333/F339 composition is pending |
| M1 to M7 | Actual isolated changed-key sets22/25/12/1/1/10/1, intended semantic assertions and exact restoration between sites | No historical prototype is substituted for current execution |

The genuine OLD epoch has35 product-semantic RED renders after actual input admission,6 full controls GREEN and1 authored expected-id error excluded from RED credit. The first compiler attempt failed setup and supplies no semantic evidence. The later failed oracle epoch and all corrections retain original source/logs. Root consumed independent final-id derivation before authorizing the bounded expected-id repins. Only the four approved existing F329 relationship suffixes changed, and its Q865 digest expectation did not change.

Actual fixed-run2 has42 admitted Ok/reopened render Results plus2 real media observations,0 mismatches and actual libtest0,1passed0failed. The new carrier is template_ranges_and_conditions_that_drop_a_header_render in the existing integration entrypoint. The seven current single-rule sensitivities have exact frozen kill sets and real intended final assertions. A separate restored build/catalogue/body0 returns all44 full records and42 input records exactly equal to the qualified fixed endpoint, with final source/config hashes exact. No missing dependent media result, setup failure or duplicate mismatch message is counted as another semantic leg.

Actual scoped strict command is pinned cargo clippy -p rdocx --all-targets --all-features --locked --offline --jobs2 --message-format=json -- -Dwarnings, with RUST_MIN_STACK8388608 and uniqueF341target. It ended0 with actual build-finished success=true and no warning/error diagnostics. Format, tracked prose, adapters and diff checks ended0. Actual independent whole working microscope `.claude/reviews/F-X341-working-pass-1.md`, SHA3e993eed6b7e3fe7bafbddaea5d528e6684ab8fc58ea1270cfef66368d087544, reports0 defects,0 smells,0 nitpicks on the exact final five-file implementation. Its source/controller oracle analysis is disclosed separately from this full assessment.

Evidence remains under `.claude/scratch/F-X341-evidence`: old-run2 actual RED, fixed-run1 preserved oracle epoch, fixed-run2 actual GREEN, campaign-run1 exact seven sensitivities/restored GREEN and scoped1 full source/diff/gates. The scoped1 manifest isb9e67dae24b71a37b8537602e81f6ef5c6220f16aba932d5a10a3a6a44f0fe4d. Final hashes are template04d99262, document4b9b30ee, integration_test329c7af1, HLD0476fd5c9c and HLD1027b7cee6, with full pins and actual copied executables preserved. No source/HLD change follows that review.

Q865 remains the sole current F329 mismatch. Existing independent archive evidence establishes two redundant Word declarations on main hyperlink starts in its retained witness, with F355's normal owner qualification and final debt still open. This story does not strip them, choose a new refusal or rewrite expected13b1e535. F329's entire failed aggregate and original expectation remain actual evidence, not a passed local control.

Final actual provider composition, installed Python, applicable schema/native Word, full workspace/union verification, sprint review and unchanged49 deterministic hash-harness qualification remain pending. No Word, external oracle, full suite or harness was rerun by this worker. The prepared checkpoint preserves all these obligations for Root's integrated acceptance. Delivery totals, completed plan/status, push, main, tags and release remain outside this worker preparation.

## Approved S96.1 delivery and S96.2 composition boundary

The user-approved106/21 sprint split bounds S96.1 F-X341 delivery to the three implemented orphan-story and relationship rules, A1 through A9 and A12, on actual integrated F-X329 and F-X331. The actual independent local44 and scoped evidence qualify that implementation. A10 retains its actual regression observations, including the failed F-X329 aggregate. A11 future F-X353, F-X333 and F-X339 composition is an S96.2 composition and release prerequisite. It does not imply those providers are completed. This prospective schedule boundary supersedes the earlier same-sprint scheduling of that future composition, not its promised behavior or required evidence.

Q865 remains a separately owned F-X355 limitation. Preserve the original70-row vector, expected13b1e535, actual9e78bd05 and failed outcome. Q-S961-INT-3172 requires actual attribution and a narrow reviewed reconciliation of the active F-X329 control before ordinary S96.1 close. No aggregate, baseline, future provider or final release pass follows from the boundary change. All applicable final installed, schema/Word, workspace, harness and sprint review obligations remain pending until performed.

INT adopts the exact bounded recommendation in independent review `.claude/reviews/S96.1-F341-F329-Q865-acceptance-boundary-codex-pass1-20261205.md`. That review identifies one contract-boundary defect and grants no product repair or acceptance-policy exception. No final story status changes here.

## Q865 final-debt reference after F395 output qualification

INT adopts the exact five-case F-X329 output ruling and independent review `.claude/reviews/S96.1-Q865-F395-five-output-contract-reconciliation-codex-pass1-20261205.md`. Q865's final whole70 requirement now uses the explicit current-epoch F-X395 lexical disposition. Historical13b remains genuine predecessor evidence, not an asserted current output. All old failed observations stay failed. No whole aggregate is yet passed, A19 remains outside that ruling, and future F-X353/F-X333/F-X339 composition plus all other final gates remain due at their adopted boundaries. This is no F-X355 implementation or completed-provider claim.

## A19 reference now qualifies the exact F395 composition extension

INT adopts the `INT adopted A19 extension of the qualified F395 output class` ruling in the sole F-X329 plan, independently assessed in `.claude/reviews/S96.1-Q865-A19-historical-F395-extension-codex-pass1-20261205.md`. Its genuine F-X331 source capture supplies the previously missing31946ffe reference. A19's same12-member package and exact1226-byte paragraph-namespace-only difference qualify the four current f7603707 rows under the same declared F-X395 policy. This expressly supersedes earlier A19-pending wording for this exact family. The independent current oracle candidate and actual whole70 outcome remain required. All historical failures, Source/raw/resource obligations, carried work and49 immutable baselines remain. No current whole pass, broad F-X355 implementation or final acceptance follows.
