# F-X311, design contract, pass 1

**Reviewed**: draft `/private/tmp/s961-f311-design-1/F-X311-design.md`, sha256 6958759d789c5742c49407d5b19d9d34d9d3e6c846313a63eaee2f6e1e434e8e, pinned at 7059ba6e. Canonical is bb20f40f, which differs from 7059ba6e only in `docs/hld/14-development-backlog.md` and three tracker files.
**Reviewer**: claude independent design reviewer
**Verdict**: 1 defect, 1 smell, 4 nitpicks

Binding decisions: Q-S961-INT-08, Q-S961-INT-09 option A and Q-S961-INT-10. F-X312 is out of scope.

## Defects

### D1. The Native RED is a compile error, which the workflow says is not a semantic RED

A7 and A10 (`F-X311-design.md:200`, `:203`), the test plan (`:242`) and the checklist (`:279`) give "does not compile on the predecessor (E0599, recorded)" as the Native predecessor RED. `/start-feature` says "A new API's absence at compile time is not a semantic RED. Use existing public providers to expose the underlying failure and keep additive API checks distinct" (`.claude/commands/start-feature.md:48-50`). `/verify` repeats that "A compile failure ... cannot replace that observation" (`.claude/commands/verify.md:87-89`).

The plan already has the material for a compliant contract:
- The underlying failure is exposed through existing public providers by the Python legs `url_direct`, `url_block_control` and `url_order`, which fail with `DID NOT RAISE` on the predecessor wheel (`:240`).
- A9 (`:202`) shows on the predecessor that the infallible Native writers accept a bad URL and fail at `to_bytes`.

Required: stop calling E0599 a RED. Classify A7, A8, A10 and A11 as additive API checks, GREEN on the fixed source and discriminated by the Native mutants N1 to N4 (`:244`). Name the Python legs, with A9 as the Native control, as the story's semantic predecessor RED. Recording E0599 can stay as an informational note.

## Smells

### S1. The two `try_` methods can still panic on an error the shared admission already returns as `Result`

Both checked variants delegate to the infallible writers (`F-X311-design.md:93-96`, `:106-111`). Those writers call `add_external_relationship_checked(...).expect(...)` (`crates/rdocx/src/document.rs:43126-43129`, `:43156-43159`). That admission returns `Err` when the owner's relationship id range is exhausted (`reserve_relationship_id_checked`, `:6392-6414`, and `ensure_relationship_capacity`, `:6502-6518`). The condition is reachable from an opened package whose relationship part already holds `rId4294967295`.

So `try_add_hyperlink_relationship` and `try_append_hyperlink` return `Result` and still panic on an error the callee already models. The plan defends this by analogy with `try_add_paragraph` (`:118`). The analogy is weaker than stated: `add_paragraph` has no reachable `.expect` on a fallible admission.

Required: choose one and record it.
- (a) The checked variants propagate the admission error with `?`, which needs a small private staging helper shared with the infallible writers. That helper is not new public surface.
- (b) Keep the delegation and add a `# Panics` paragraph to both new doc comments (`:90-92`, `:102-105`) naming relationship id exhaustion.

Either choice stays within option A of Q-S961-INT-09.

## Nitpicks

### N1. Dependency readiness predates F-X312's registered edge

`F-X311-design.md:188` says F-X312 "needs no ordering with F-X311 beyond the usual merged-tree checks". At canonical bb20f40f the F-X312 entry says `**Depends on**: F-X311` (`docs/hld/14-development-backlog.md:9363`). Update the sentence and the pin note at `:9`.

### N2. The publish dry run named is not the canonical gate

`F-X311-design.md:248` and `:266` name `cargo publish --dry-run -p rdocx` "in `/verify --full`". The `--full` packaging step is the workspace dry run with every internal crate patched to local source, followed by the 10 MiB `.crate` assertion (`.claude/commands/verify.md:180-214`). An unpatched `-p rdocx` run verifies against registry dependencies instead. Cite the verify step so the risk row "Public API of a published crate" points at the check that actually runs.

### N3. "The only `url` parameters" misses the `Hyperlink` constructor

`F-X311-design.md:44` says `_rdocx.pyi:1561-1562` and `:1637` are the only `url` parameters. `Hyperlink.__new__` also takes `url: str | None` (`crates/rdocx-py/python/rdocx/_rdocx.pyi:505-514`). That constructor builds a snapshot value and writes nothing, so the conclusion holds. Reword it to "the only `url` parameters that write a target".

### N4. The HLD 14 addition leaves the entry's spec reference stale

`F-X311-design.md:262` appends a sentence to the F-X311 entry. The plan also edits the HLD 04 Word facade paragraph (`docs/hld/04-opc-and-packaging.md:727-732`) and the HLD 10 Native relationship paragraph. The entry's **Spec reference** (`docs/hld/14-development-backlog.md:9353`) names only "relationship parts" and "Python story links". Add the two edited paragraphs.

## Verified facts

- **Product source pin.** `git diff --stat 43ecf281 7059ba6e` touches product code only in `crates/rdocx-py/src/paragraph.rs`, `Cargo.toml`, `Cargo.lock` and `tests/test_core.py`. 7059ba6e to bb20f40f touches only HLD 14 and trackers. The plan's pin claim holds.

- **Placement.**
  - At 7059ba6e, `append_run` (`crates/rdocx-py/src/paragraph.rs:588-684`) stages the relationship with infallible `add_hyperlink_relationship` (`:614`) on non-Related routes, and with `add_hyperlink_relationship_to_story` (`:611`) on Related routes.
  - It then edits the candidate (`:634-636`, where the tooltip is checked by Native `add_hyperlink_with_tooltip`) and resolves `location.native` (`:642-646`).
  - Next comes the F-X310 Body block with `label` set to `"hyperlink text"` when `url` is present (`:637-641`, `:651-654`), and then `prepare_word_revision` (`:655-656`).
  - The proposed `if let Some(url)` check inside that block (`F-X311-design.md:130-137`) therefore follows every existing refusal and the text refusal, and precedes publication. Nothing before it leaves the staging clone, as F-X310 contract pass 3 verified.

- **Full order.** The eight steps at `F-X311-design.md:148-158` match the source. The "both 7 and 8" caveat is stated. The inventory found no Body input that publication refuses.

- **Already-refusing routes keep class and message.** `url-inventory-fixed-r3.json` gives `PackageError` naming the owner's relationship part for:
  - `paragraph_add_hyperlink` on cell, xml cell, related, header, footer, footer cell, footnote, endnote and comment
  - every `add_hyperlink_to_story` and `set_hyperlink_url` row
  - the HTML rows

  The new check sits inside `matches!(&location, ParagraphLocation::Body(_))`, so none of these routes reaches it. The Base and F-X310 wheel inventories differ only in `order` rows `bad text, bad url` and `bad text, good url`, both explained by F-X310.

- **A12 row list.** Exactly eight rows of the F-X310 wheel inventory show accept then fail on a Body route:
  - `paragraph_add_hyperlink` `body_direct_fresh|bad_url` and `body_block_control|bad_url`
  - `order` `bad url position astral`
  - the five `valid` rows `invalid body_direct_fresh|...`

  These are the eight A12 names. Every other row already refuses, or accepts a carriable character.

- **Writer inventory.** Every non-test caller of `add_external_relationship_checked` and of the hyperlink writers is accounted for:
  - `crates/rdocx/src/document.rs:32113`, `:32847`, `:35888`, `:35957`, `:39054`, `:43128`, `:43158`
  - `field.rs:6161`, `:6193`, `:21820` (mail merge source, a different relationship type)
  - `html.rs:4144`
  - the in-place retarget at `document.rs:39045-39047`
  - comparison's `add_external` (`comparison.rs:2134`)

  The ODT and RTF code only flattens hyperlinks on export (`odt.rs:755-758`, `rtf.rs:609-612`). `odt.rs:5871` is inside a test. `rdocx-cli` and `rdocx-wasm` contain no hyperlink writer. `safe_hyperlink` refuses ASCII controls and whitespace and admits non-ASCII (`html.rs:2453-2469`). Mail merge refuses with `"mail-merge external URI"` (`field.rs:20879-20881`).

- **Native signatures and side effects.**
  - The current signatures are `append_hyperlink(&mut self, text: &str, url: &str)` (`document.rs:43123`) and `add_hyperlink_relationship(&mut self, url: &str) -> String` (`:43153`). Neither checks characters.
  - The proposed `try_add_hyperlink_relationship(&mut self, url: &str) -> Result<String>` and `try_append_hyperlink(&mut self, text: &str, url: &str) -> Result<()>` match Q-S961-INT-09 and Q-S961-INT-10 exactly.
  - Both run every check before delegating. A refusal therefore calls no `clone_for_staging`, reserves no id and, for `try_append_hyperlink`, pushes no paragraph (`:43130-43140`).
  - `Error::Oxml` from `?` on the `oxml_core` result is the existing `#[from]` conversion (`crates/rdocx/src/error.rs:10-11`).

- **Semver.** `v0.17.0` is tagged and is an ancestor of HEAD. The workspace version is 0.17.0 (`Cargo.toml:34`). Adding inherent methods is the additive pre-1.0 change HLD 10 describes at 7059ba6e:3709-3712. The statement is correct.

- **Positions.** `https://example.com/` has 20 scalars, so the samples give characters 21, 23, 22 (UTF-16 23, bytes 25), 21 and 21, as stated at `F-X311-design.md:142` and `:253`.

- **A1 to A12 discrimination.**
  - The exact `hyperlink URL` message in A1 rejects a missing, C0-only or direct-only check and a wrong position.
  - The fresh-twin comparison in A1 rejects a leaked id or a commit before refusal.
  - A3's tooltip, two-level and text steps reject M1 (checked variant at `paragraph.rs:614`) and M4 (URL before text), each RED only in `url_order`.
  - The exact `PackageError` regex in A4 to A6 rejects M3 and any shared admission check.
  - A7's unchanged `to_bytes` rejects N1.
  - A10's text, both-invalid and paragraph-count cases reject N2, N3 and N4.
  - A9 pins the infallible and story writer contract and compiles without new API.

- **Test placement.**
  - At 7059ba6e, `test_body_paragraph_text_refuses_non_xml_characters` is at `crates/rdocx-py/tests/test_core.py:14653` with thirteen legs.
  - The helpers are at `:757`, `:14569-14600`, `:23611` and `:23626`.
  - The named controls are at `:1738`, `:1780`, `:3833`, `:6796`, `:17640`, `crates/rdocx/src/document.rs:86637`, `:86661`, `:86695` and `crates/rdocx/src/epub.rs:5900`, `:5925`.
  - No new test file or binary is added.

- **HLD text.**
  - The HLD 04 paragraph at `docs/hld/04-opc-and-packaging.md:727-732` names `add_hyperlink_relationship` as quoted.
  - The HLD 10 anchors exist at 7059ba6e: "These additions do not add a trait..." at 1792-1793, and the F-X310 sentence ending "internal hyperlink refusal." at 1814.
  - The proposed sentences state the labels, the text-first order, the routes that already refuse and the absence of new binding surface, all consistent with the source.

- **Risk routing.** The rows "Public API of a published crate", "WASM or PyO3 bindings", "Shared semantic behavior" and "Grammar, scope ..." apply and are routed. No new crate edge exists, because `rdocx` and `rdocx-py` already depend on `oxml-core`.

## Not completed

- No build or test was run. The probe logs were read, not re-executed.
- The Native A9 story-writer messages (`header1.xml.rels`) were inferred from the Python inventory and the `Error::Opc` display. They were not run natively.
- The `Document.from_markdown` rows (`F-X311-design.md:41-42`) were not traced in source.
