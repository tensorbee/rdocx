# F-X344, contract and readiness, pass 1

**Reviewer**: Codex /root/contract_360_fresh, independent of the F344 rev2 designer and custody prototype author.

**Scope**: Read-only current contract/readiness audit, not an implementation microscope or approval. Custody HANDOVER read first, followed by complete canonical rev2, actual current importer and writer, applicable335/337 contracts and retained observations. Only this report and its private seal are written.

**Verdict**: 0 defects, 1 smell, 0 nitpicks. No new shipping defect or duplicate outside story is registered here.

## Defects

0 defects established in this bounded design audit. No fixed product exists or was executed by this reviewer.

## Smells

### S1, delayed diagnostics leave competing resource-error priority unspecified

`.claude/plans/F-X344-design.md:37`

The proposed route collects events, pairs candidates and diagnoses unsupported raw HTML afterward. Individual and combined resource bounds are required at line55, but the contract does not state which existing failure wins when more than one bound is exceeded. This is an observable design consequence for unsupported HTML whose behavior is otherwise meant to remain unchanged.

Today `crates/rdocx/src/html.rs:610` checks retained bytes for each original event, then line636 immediately diagnoses that raw event and enforces the diagnostic cap. A later retained-text/event/depth failure is never reached if an earlier unsupported event already exhausts diagnostics. The uncompiled custody candidate defers all such diagnostic checks until after that complete first pass at `custody/probes/html.fix.rs:636` and `:687`, where custody means /Users/atulsharma/rdocx-temp-custody-20261112/s961-f344-design-1.

A concrete discriminator is inline unsupported `<b>x</b>abcdefghij` with input/nodes/depth comfortably admitted, diagnostics0 and retained_text8. The original order reaches the first b diagnostic while retained text is still3bytes. A first-pass-only budget check reaches the later retained-text overflow before the deferred diagnostic. Error::Html exposes the message as well as location. This is static path proof of the ordering difference, not an executed probe or claimed shipping regression. The existing23-case corpus independently establishes that inline b is unsupported, but does not execute this dual-limit combination.

Before selecting the prototype behavior, define priority for simultaneous limits on unchanged unsupported events and on newly admitted pairs. Recommended: preserve established precedence for unaffected inputs, state any necessary intentional new precedence explicitly, and add small-limit assertions for both orders. Do not merely assert is_err, since that cannot discriminate this change. Include early unsupported HTML versus later oversized Text and later event/depth exhaustion. This is one contract-closure item, not a new general budgeting API request.

## Nitpicks

0 nitpicks found.

## Exact acceptance and container semantics

The current writer's three Mark names are del/strong/em, yielding exactly the six paired spellings. Current importer project_markdown drops both Html and InlineHtml. Restricting recognition to complete exact InlineHtml text correctly excludes uppercase, attributes, whitespace variants, aliases, comments and block Html, while Code and escaped Text stay literal. See current markdown.rs:680 and html.rs:575. No general raw HTML or HTML5-repair permission follows.

The rev2 parent rule is coherent if every actual pulldown End retires unmatched openings from the container being left. Numeric depth is safe only together with that retirement. Equal-depth siblings must not share openings. An opening in the parent can survive a nested child and match after it, while a closer inside the child cannot close the parent opener. Top-of-stack matching gives the stated partial recovery for crossed strong/em without searching below the top or popping a mismatched mark. The custody candidate's decrement-then-pop rule implements that intended distinction statically. Actual pinned parser events support InlineHtml versus HtmlBlock classification for the retained eight forms. No new parser execution occurred here.

Before product work, make the sibling/reset discriminators actual assertions: separate paragraphs, sibling links, two delimiter containers, a valid parent pair spanning a nested delimiter and a mismatched closer followed by a later valid top-stack closer. These are concrete realizations of existing A4, not extra acceptance rows or new stories. Preserve original event ranges, multibyte offsets and stable source ordering.

## Budget, mapping and consumer boundaries

Original event count and retained raw-text bytes must be measured before filtering. Paired tags add real HTML nodes/depth and output bytes, so the existing HTML preflight/DOM checks must run on the emitted balanced projection. Default depth256 includes wrapper nodes, not255tags by assumption. The recorded old deep300 acceptance is an intentional predecessor behavior to change, not proof of a fixed refusal. Existing input/output byte, event, retained-text, diagnostics and DOM limits remain separate assertions. No new universal allocation or runtime bound is claimed.

The actual public method at html.rs:891 projects Markdown, performs existing HTML import/template work, maps links/images back to original event ranges, checks combined diagnostics and stably sorts them. Both file APIs share this projection, including the local-image discovery path. Changing emphasis events must not change source_elements ordering or use generated HTML coordinates as Markdown offsets. Small project_markdown Limits tests cannot alone prove the public combined-diagnostic path, which uses defaults at line926. Use an actual public combined-limit control or explicitly shared private implementation seam, not a copied test-only merge. This is a concrete test-setup requirement within existing A5/A8.

Template resource/relationship refusal must leave original package and handles unchanged. Direct HTML import, explicit images, local-image safety, existing code behavior and Python/CLI delegation remain separate controls. F351 already owns br import and is not duplicated or widened here.

## Fourteen-space current-provider reconciliation

Current importer hash matches rev2 exactly. Current writer b6398b97 is F335 plus F337 composition, not custody's old07ccb427writer. Both providers are currently done at their LOCAL checkpoints, with final riders retained. The F335 final SWEEPS-VERIFIED source contains all14spaces and28reader rows with historical zero reported failures. The plan's counts agree with those rows. Those are historical writer judgments, not current F344 import/reexport evidence.

Use a/b/r/s/u/v/w/ze/zg/zl/zr/zu/zv/zw. Authenticate the actual producer and probe adaptations. Adding code:false to old Marks literals is necessary instrumentation reconciliation with the current F337 struct, not a shipping writer edit. Old judges explicitly skip touching-code x rows and compare non-whitespace characters. Rev2 correctly requires those exclusions to be counted/replayed under current F337, rather than inherited silently. F337's exact whitespace/special-character guard is still required because those judges cannot prove it. Keep F349's separately declared complex-field projection losses visible, with no new omissions normalized away.

The actual current regression anchors are markdown_emphasis_reads_as_emphasis_beside_every_neighbour at regression_test.rs:406387, markdown_adjacent_code_runs_read_as_written at :406984 and markdown_code_special_characters_keep_exact_written_text at :407264. The current A12 pin at :406943 still records the intended lost second bold a/two diagnostics. Update only that labeled trade after actual Base semantic RED/fixed GREEN. Retain writer assertions and both F337 guards. The draft already instructs re-pinning Base locations, so its older line numbers are not a separate finding.

## Evidence and limitations

Canonical rev2 SHA256 6bb57854085278b9f4fe4e35996ffe24cb4056fe3927dd67e4848f7b128b70d4. Importer SHA256 1239c9bd66afca10f2e320ec11ff462e69092eb77824f609de3befa79ef8d579. Writer SHA256 b6398b97e135f5b1b079a7a987696bfe0ec0386f7d3ca98c245e229f37ed7429. Current Cargo.lock pins pulldown-cmark0.13.6. Canonical sprint/s96.1 was clean when inspected, F344pending and335/337done.

All10files listed by custody codex-readonly-r2/SHA256.json authenticate exactly, manifest SHA256 0896f839600211478ff3a877e03d991b1987607ecd5a4b75dfb49fa3b94cb8af. Its actual23-case predecessor observer reports11mismatches, both file APIs lose the fallback bold and deep300is accepted. The observer prints mismatches, so child0 is not semantic GREEN. The retained event trace has8forms. The retired parser rlib has no post-run identity proof, exactly as the handover states. No retired target or executable was reused here. F335 SWEEPS-VERIFIED SHA256 d390ddb09b84c934b3fbfb2480e02852a7fcba73d8157dabeb7595e1946ab8b5 is historical only.

No Cargo, Source edit, claim, status/plan change, executable replay, external access or baseline write occurred. Custody files and current product pins remain unchanged. Every new discriminator in this report is UNEXECUTED. No fixed GREEN, mutant kill, current14-space result, sample/hash pass or implementation approval is inferred.

## Smallest recommended next phase

First close S1's priority decision in the sole draft. Then authorize existing-file TESTS-ONLY work in html.rs and the existing regression entrypoint on a freshly authenticated Base/target. Add exact six-tag/top-stack/sibling/reset tests, source-range and overlapping-limit assertions, a near-limit valid pair and the actual deep refusal target. Preserve unrelated controls and retain actual Base semantic RED with compile/setup failures distinguished. Only afterward grant the narrow html.rs pairing product phase. Prove that small contract before running the current14-space streaming import/reexport and both pinned judges. No broad writer repair, F351 br or F349 projection transplant is selected.

All already named14-space, nine-mutant, consumer/API/resource, scoped/HLD, samples/hash49, Python/CLI/Word/binding/CI/SemVer/F286/final verification/review debt remains. Missing pending execution is not manufactured as a finding. This is not implementation approval. The audit ends with this report and private seal. All ownership returned to Root.
