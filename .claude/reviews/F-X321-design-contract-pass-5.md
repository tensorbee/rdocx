# F-X321 design contract pass 5

Reviewer: independent design contract reviewer, S96.1. I wrote passes 2 to 4 and did not write the draft.

Subject: `F-X321-design.md`, sha256 b6d1b1140f44c62caf55056c475d602ec854e9eec1ed4e17170cf52ed8762f02, draft revision 5 of 2026-11-13. Revision 4 is `F-X321-design.rev4.md`. `probes/k13_record.sh` still hashes to 9a8f4733 and `probes/f321_transcribe.py` to 3bfdf288, so neither changed since pass 4 and the script was not rerun.

## Base and method

Canonical `sprint/s96.1` is 12242c37, the plan's new pin. Since f32b593f it carries F-X301 (f70055f6, checkpoint 12242c37), plans, reviews and trackers. F-X301 touched no file under `scripts/`, `.github/`, `CLAUDE.md`, `Cargo.toml`, `crates/rdocx-wasm`, `crates/rpptx-wasm`, `crates/oxml-chart`, `crates/oxml-drawing` or `crates/rpptx-oxml`, so those citations cannot have moved.

In a `git archive 12242c37` export at `/private/tmp/s961-f321-cp5-export`, `f321_bump_rev3.py` printed `106 edits` and `cargo update --workspace --offline` printed 26 `Updating` lines. With line numbers stripped, `git grep -I -E "0\.1[57]\.0"` outside `docs/sprints`, `.claude/plans` and `.claude/reviews` gives the same output at f32b593f and 12242c37. The export was removed with `rm -r`, and `ls -d /private/tmp/s961-f321-cp5-*` matches nothing. No tracked file was edited.

## Pass 4 findings against revision 5

| Pass 4 | Status | Evidence |
|---|---|---|
| S1 | Closed | Q-F321-4 (`:379`) is answered with provenance 2fa1bdd6, which matches the CURRENT_SPRINT section "F-X298 README example repair". Dependency readiness (`:265`) puts the landed repair in the claim gate, beside 82d55a77 at `:263`. The first checklist item (`:359`) checks its ancestry. The handoff paragraph (`:159`) makes a README doctest failure in the script a claim gate failure, not a K13 handoff |
| N1 | Closed | Pinned at 12242c37, and the citations below were checked by content |
| N2 | Closed | Step 3 (`:146`) now covers any non-zero exit after the fixed point and keeps `target/package` and the transcribed files uncommitted for diagnosis |

Citations spot-checked at 12242c37 by content:

- **F-X301 fields:** `FontFile` at `crates/oxml-layout/src/font.rs:44-49`, with `pub data: Arc<[u8]>` at `:48`. `ImageData` at `crates/rdocx-layout/src/input.rs:86-92`, field at `:88`. `PositionedElement::Image` at `crates/oxml-layout/src/output.rs:394-400`, field at `:397`.
- **K10 tests:** `rpptx_render_dependency_direction_is_one_way` at `crates/rpptx-render/src/lib.rs:5466`, its literal at `:5507`. `rpptx_is_an_explicit_publication_candidate` at `crates/rpptx/tests/integration.rs:21958`, its literals at `:21963` and `:21966`.
- **Fixtures and producer strings:** `crates/rpptx/src/lib.rs:41164` sets `Some("1")`. The `00.0015` fixture is at `crates/rdocx/tests/regression_test.rs:299034`. `/Producer (rdocx-pdf)` is at `crates/oxml-pdf/src/writer.rs:3376`.
- **HLD lines:** HLD 10 `## Packaging` is at `:4183`, its current-identity paragraph at `:4188-4196`. HLD 04 `XX.YYYY` is at `:276`. The HLD 12 wasm-pack pins are at `:4207` and `:4687`. The HLD 15 lines `:715`, `:736`, `:740`, `:753`, `:761` and `:1516` read as K17 and HLD impact cite them.
- **Unchanged positions:** `rdocx_app_version` (`document.rs:9561`), the OPC call sites (`:29422`, `:29453`, `:30227`, `redaction.rs:1746`), their definitions (`crates/oxml-opc/src/package.rs:558`, `:873`) and the AppVersion tests (`integration_test.rs:1772`, `:1796`) are where the plan says.
- **BACKLOG at 12242c37:** F-X301 and F-X319 `done`. F-X286, F-X298, F-X306, F-X308 and F-X318 `in-progress`. F-X322 and F-X323 `pending`. This matches `:259`.

## Claim gate check

The repair branch `work/f-x298-readme-claude` holds 47155e41, subject "F-X298, migrate the rdocx-oxml README body example to shared content". It changes `document.body.content.push(BodyContent::Paragraph(Box::new(paragraph)));` to `document.body.content.push(Arc::new(BodyContent::Paragraph(Box::new(paragraph))));` and adds `use std::sync::Arc;`. It also holds ba3eac8c, a one-line HLD 10 signature change in `measure_content`, outside the Packaging paragraph that F-X321's HLD impact replaces, and with no line shift.

The planned squash subject equals 47155e41's subject. A subject search in the claim Base history therefore finds the repair whether the INT squashes, rebases or merges it. Both conditions the plan names are mechanical, and they are correct for this repair:

- the subject is present in `git log --format=%s` of the claim Base
- `crates/rdocx-oxml/README.md` there has no bare push

The README gate in `k13_record.sh` backs them up as the final proof. One wording point is a nitpick below.

## Regression check

The rest of the plan reads as in revision 4, apart from re-cited lines and the S1 and N2 text. The K13 procedure, the INT decision, the INT commit steps and the HLD impact sentences are unchanged in substance and were verified in pass 4.

## Nitpicks

- **N1.** `:265`, `:359`. The plan states the two claim gate conditions in prose. It gives no commands, and the subject's provenance is the work branch commit, not the 2fa1bdd6 tracker text. Suggested exact checks at the claim Base `BASE`:
  - `git log --format=%s BASE | grep -Fx 'F-X298, migrate the rdocx-oxml README body example to shared content'`
  - `! git grep -nF 'content.push(BodyContent::' BASE -- crates/rdocx-oxml/README.md`

  The grep fits the actual `Arc::new` repair. It would also flag a valid `.into()` repair like the revision 4 stand-in, so the README gate stays the authority.

## Counts

Defects 0, smells 0, nitpicks 1.

Verdict: approve
