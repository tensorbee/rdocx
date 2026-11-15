# F-X351, design contract, pass 1

**Reviewer**: Codex contract_331_333, independent of original designer contract_337 and the INT draft reconciliation.

**Reviewed**: Full canonical F351 draft0e04ed15bcb47f8f987a99982e1dae5bbdae43c08541d2d4e753392b3794f972, approved F344 contract46fbf475c09a3f5f688af0709c71baf7f08cef2c716a33e35fab0144faa2caea, actual current writer/importer/public callers, cited HLD and retained21-case parser observation packet.

**Verdict**: 0 defects, 1 smell, 0 nitpicks. Contract closure remains pending S1. No implementation or acceptance approval is supplied.

## Defects

0 defects found. No product execution or runtime defect is claimed by this review.

## Smells

### S1, Add a discriminating break-plus-unresolved-segment priority case

`.claude/plans/F-X351-design.md:135` adds a precise new composition rule: an eligible break contributes no definite raw-HTML drop inside a live F344 segment, retains its original charges, and a failing original event is excluded without suffix inspection. However, the test matrix at `:82`, resource criterion at `:91`, local test plan at `:100` and mutation list at `:104` name generic budget/range/context checks without a concrete eligible-break plus unresolved-emphasis plus hard-cut observation or corresponding wrong-decision mutant. Existing F344 priority literals at `.claude/plans/F-X344-design.md:134` through `:148` contain no break. The actual21-case parser program at `/private/tmp/s961-f351-codex-design/events.rs:1` observes event classifications only, with no configurable limit or composed arbitration execution.

A plausible wrong implementation converts admitted breaks correctly on successful segment emission, but leaves their original raw events marked as definite drops in failure arbitration. All ordinary successful heading/cell break cases and unchanged F344 priority literals can pass. A hard cut then incorrectly returns the diagnostic-limit error before the original retained-text/event error. Skipping original tag charges, retiring the opener at a break, or inspecting a later closer are distinct wrong implementations of this same promised boundary.

Add named local A4/A5 composition rows and a meaningful compiled mutation before closure. A concrete proposed heading input is `# <em>x<br>abcdefghij`, with diagnostics0, retained_text9 and generous other bounds, paired with the same admitted prefix plus a closer beyond the failing text event. First assert actual pinned parser events/ranges and the original prefix charge4+1+4. Then require the retained-text error for both, no eligible-break drop, no failing-event diagnostic and no suffix classification. Include a TableCell counterpart with independently qualified parser/count premises. Also distinguish a cut ON the original break event from a later cut, using actual admitted event membership rather than guessed table counts. Keep a completed-pair positive and a noneligible spelling/image-alt control so that globally suppressing raw diagnostics cannot pass.

The literal/configuration above is proposed and unexecuted in this review. The requested closure is a bounded discriminator of the already adopted rule, not another parser, all-input diagnostic pass, new resource policy or scope extension. Preserve all original F344 priority rows. A variant that makes only eligible buffered breaks definite drops during cut arbitration must compile and fail this new assertion. Merely repeating an ordinary break-count mutant does not prove this failure path.

## Nitpicks

0 nitpicks found.

## Source and callable audit

Current importer SHA1239c9bd66afca10f2e320ec11ff462e69092eb77824f609de3befa79ef8d579 and writer SHAb6398b97e135f5b1b079a7a987696bfe0ec0386f7d3ca98c245e229f37ed7429 match the plan and retained packet. Both plan hashes remain exact at report creation. F344 is approved but actual formal completion remains a claim blocker for F351, as specified at F351plan:26. No running F344 worker or target was inspected or used.

Writer heading emission at `crates/rdocx-html/src/markdown.rs:374`, one_line at `:645`, body cell collection at `:1745` and chart-cell escaping at `:1776` establish the exact lowercase spelling and normalization. Code-span/newline, page-break-to-space, trimmed edge and multiple-cell-paragraph behavior remain explicitly limited. Chart titles are ordinary paragraph output and intentionally outside the registered heading/cell permission. No unperformed chart-title round trip is invented as another finding.

Current `project_markdown` at `crates/rdocx/src/html.rs:575` checks whole input, original event count, original depth/retained text and image/link source bookkeeping before raw drops. Raw tag text contributes its UTF8 byte length at `:610`. Existing image depth at `:623` is the correct separate exclusion axis: heading ancestry alone cannot distinguish image alt content. F351 requires exact whole InlineHtml text and actual Heading/TableCell context, matching exits, no new container from HardBreak, and no source_elements entry. It preserves F344's six-tag pairing and its source-range/status machinery. S1 concerns explicit proof of that composition, not a disagreement with the stated mechanism.

The pinned pulldown0.13.6 HTML writer handles HardBreak in its existing html.rs:128. Native HTML handling maps br to InlinePiece::Break at `crates/rdocx/src/html.rs:3872`, then charges a run before `paragraph.add_line_break` at `:4182`. That method at `crates/rdocx/src/paragraph.rs:1125` stores BreakType::Line. Existing lower text parsing, writing and extraction preserve Line/default-line semantics and LF. The plan correctly promises normalized native line breaks, not original CR spelling, run boundaries, page/column distinctions or newly styled break runs.

Four unchanged Native routes are actual `from_markdown(&str)`, `from_markdown_with_options(&str, Option<&Document>, &[HtmlImageResource])`, `open_markdown(path)` and `open_markdown_with_local_images(path, Option<&Document>)` at html.rs:878-947. Projection precedes HTML/template/resource work. Combined diagnostics and stable original-byte sorting remain at :922-944. Python from/open signatures at `crates/rdocx-py/src/document.rs:13540` retain optional template and image triples and delegate through imported_text. CLI at `crates/rdocx-cli/src/commands.rs:788` calls the local-image Markdown route. No new numeric field/unit/default, public API, binding, feature, module, file, fetching behavior or Source authority is proposed. Template bytes/held-state atomicity and existing later-stage refusal remain acceptance obligations, not new lifetime guarantees.

## Acceptance and evidence limits

A1-A3 retain zero/one/many, all heading levels, table head/body/chart cells, aliases of source layout through real contexts, marks/links, code/escaped/body/block/image exclusions and save/reopen typed break/text observations. A4/A5 retain exact source ranges, original charging, downstream DOM/run/output/combined limits and atomic refusal. They need S1's specific new coupling discriminator. A6 preserves all four Native APIs, templates/resources and current F344/F337 controls without an unrelated broad rerun. A7 keeps BOTH pinned break-aware readers, explicit expected owner/text/break/mark tokens and original versus import/reexport inputs in the final union. A whitespace-blind F335 judge or importer agreement is explicitly insufficient. A8 retains seven samples and immutable49 output/hash debt without baseline recording. No acceptance row, expected character, reader or final Native/Python/CLI/Word/schema/Source/SemVer/CI/F286/full-verification/review/delivery obligation was removed by local/final scheduling.

The parser packet COMMANDS/PREFLIGHT/POSTGUARD, events.rs and events.log were read. They attribute compiler0, child0 and21 parser cases with matching nine recorded pre/post hashes. This audit verifies those retained records and current source applicability, not retired dependency files or reexecution. It borrowed no artifact and ran no executable, Cargo, prototype, oracle or product test. The package has no HANDOVER.md at the inspected path. No substitute handover or seal was written.

HLD10 is the stated impact file and the scoped grammar/resource/source-location/typed-break risk routes are appropriate. Direct HTML import and existing OOXML serialization are unchanged. Independent source inspection establishes no additional defect, smell or nitpick. All fixed importer, original/fixed RED-GREEN, compiled mutant, strict gate, current integrated F344 provider and final oracle/native results remain unperformed by this review.

## Return

Only this designated review file was written. No Source, plan, status, progress, seal, manifest, target or evidence packet was changed. The pass ends here and all ownership returns to INT. Remediation and actual independent affected closure must be separate phases.
