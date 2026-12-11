# F-X405 Q1719 feature-gates candidate pass 1

Independent narrow review of four preexisting optional-parser test-item gates and the prospective plan appendix. The reviewer authored the earlier F405 snippet, so that snippet is excluded from independent reassessment. Only its byte preservation is checked here. No source, plan, scratch, progress, configuration, runtime or target was changed.

## Custody and preservation

Authenticated all24 members of `.claude/scratch/F-X405-Q1719-feature-gates-proposal1-20261130/MANIFEST.json`, SHA-256 `5e27a90cc542d250c0bcfe7ed2e21aed4cef31f6bb0b97ab675b18d145974c58`. Read the complete four-hunk diff, census, provenance, appendix and preservation material. Proposed appendix is2346 bytes, SHA-256 `75bfa70511896016d7239761009b538580b2800c0d3e5588ace73a1b25a2dc82`.

Candidate carrier is45432378 bytes, SHA-256 `3e34b873f9bd3269d20471bd031c455e5e6064f1feb726bb4f30a33fcf392096`. Independently removed only the four named new attributes and recovered complete45432250-byte Source1 `5b2649eeebb9048779c43d7147116851e22ec7c587d671aefb7572336b4b5dc7`. The actual worker remains exactly that beforeimage, with progress61474ea3 unchanged. All355 before-source inputs, configuration30 and HLD5 authenticate. The complete18907-byte F405 suffix is exact.

## Findings

Defects: **0**.

Smells: **0**.

Nitpicks: **1**.

### N1. The from_markdown provenance citation names another method

`.claude/scratch/F-X405-Q1719-feature-gates-proposal1-20261130/HANDOVER.md:7` says document.rs36140 gates from_markdown. In the pinned worker that attribute gates reserve_html_drawing_id. The actual from_markdown implementation is `crates/rdocx/src/html.rs:1034`, and its absence without html-import follows the module gate at `crates/rdocx/src/lib.rs:35`. The census also lists the misleading document citation at `FOUR-ITEM-CENSUS.json:403`.

The actual optional-feature conclusion and candidate are correct. This is a documentary location nit, requiring no production, API or configuration change. The immutable packet was not corrected here.

## Gate and error assessment

The candidate adds exactly one html-import cfg attribute to each of the four named preexisting test items, preserving prior test attributes, names, bodies, fixtures, literals and assertions. Whole-file inverse equality proves no other code was gated, rewritten or removed. Existing neighboring tests already use this item policy.

The real feature at `crates/rdocx/Cargo.toml:26` activates optional pulldown-cmark and scraper. pulldown-cmark is optional at `:43`. The importer module is gated at `crates/rdocx/src/lib.rs:35`, its public HtmlReadResult export at `:112`, and from_markdown belongs to that module. The four bodies depend on those unavailable parser/API names. Gating their complete items is therefore consistent with the actual optional dependency rather than changing production defaults to obtain a build.

Authenticated the failed BUILD raw/diagnostic provenance and matched all43 diagnostic objects exactly to the four actual function intervals:26 line-ending/delimiter,12 emphasis,4 adjacent-code and1 literal/positional-tab errors. Their names are pulldown_cmark, HtmlReadResult or from_markdown. All precede the F405 append. This proves the observed compiler frontier, not successful compilation of the candidate or semantic RED in the thirty new rows.

Default features include html-import at `crates/rdocx/Cargo.toml:20`, and all-features includes it. Those configurations retain all four complete oracles. The no-default carrier excludes only these parser-dependent items. No feature/default/dependency/API, production source, command or flag changes. The plan appendix explicitly preserves no-default regression/integration execution, all21 selectors/four configurations and the full later all-features/differential duties.

The earlier syntax-extraction failure remains preserved and distinguished from the later corrected four-item parse receipt. Neither syntax parse is a typecheck or test execution. Prior default CHECK and version observations remain their source-bound receipts, not new candidate results. The original failed baseline supplies no F405 runtime or RED credit.

## Disposition

The narrow candidate and bounded prospective appendix have no defect or smell. Root may adopt the amendment and authorize application, followed by a distinct applied review and separately granted resumed baseline. This report does not approve or independently re-review the author's F405 snippet. Prior Root reviews retain their exact-byte applicability.

All original bodies remain required in their enabled configurations. Both configuration domains, actual baseline semantics, complete LOCAL/provider/composed gates, HLD, source/work/error obligations and final riders remain pending at their proper boundaries. No runtime, target reuse, provider status or completion follows from this candidate assessment.

END. Return control to Root.
