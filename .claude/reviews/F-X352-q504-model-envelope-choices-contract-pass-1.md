# F-X352 Q504 model-envelope choices contract pass 1

Reviewer: Codex, independent of this candidate author. Adjacent authorship disclosed: I authored the predecessor public-model-root feasibility inventory and the separate Field-sink priority choice proposal. I did not author this model-envelope candidate. This pass assesses only its bounded policy proposal, not source readiness or runtime behavior.

Candidate: `.claude/scratch/F-X352-q504-model-envelope-choices-20261122/CONTRACT.md`, SHA-256 `ee9811bc14af1762cc6a6ac488ba5b9289aa5b50fed1c08376edfae605d1052f`. Manifest SHA-256 `04b513734871a0dbd991062c7aef81fc8b6e4e647324bc737a119c19e27c2bc3`. Read HND first, then full contract/PINS and actual relevant frozen source. All three manifest members and all 14 immutable pinned inputs authenticate. Sole-plan/progress hashes are historical observations, not a claim of present freshness.

## Findings

Defects: 0.

Smells: 0.

Nitpicks: 0.

## Assessment

The proposal is coherent as an explicit NEW MODEL-only Resource policy. Its equation is cumulative new declaration bytes `N_next <= K*B_model`, checked arithmetically, while old capture and normalization gates remain separate. It explicitly excludes using historical checked/pending counters, scalar values, generated output or normalization allowances as held input. It acknowledges that zero or insufficient eligible storage can newly reject a previously accepted operation. This is an honest policy choice, not proof of preserved acceptance or additional Original/Source entitlement. See candidate `CONTRACT.md:15`, `:20`, `:22`, `:29`, `:40`, `:43`, `:45` and `:63`.

The early setter frontier matches actual source. Frozen LT `text.rs:6512` validates replacement runs before creating `model_field` at `:6513`. Its old locked guard is `:6518`. The existing validator acquires its scope at `:9007`, checks text/attachment at `:9010`, resolves root metadata at `:9020`, validates raw content at `:9030`, writes at `:9036` and performs strict validation at `:9042`. Acquiring after scope creation but before that first content step is early enough to cover those possible writers. The candidate expressly discloses new acquisition failures before unvisited old errors and preserves their old relative order, rather than claiming unchanged total error precedence. Empty runs are covered outside the loop, and the proposed numeric owner survives the validator into the setter. Exact factoring and every validator consumer are correctly left as source-contract gates. See candidate `CONTRACT.md:51`, `:53`, `:55` and `:57`.

A numeric stack owner and borrowed parent are plausible without retaining the immutable input borrow through later mutation, but this pass does not certify exact callable or borrow-checker feasibility. The candidate makes that limitation explicit. It does not seed child parses, upgrade Weak receipts, infer parents from Source identity or renew capacity after cloning/output. Its byte-slot dedup, cycle/growth behavior, collection reserves and all-entry routing remain required proof gates. These are substantive open source obligations rather than claims that a ready helper exists. See candidate `CONTRACT.md:55`, `:65`, `:67`, `:71` and `:78`.

The extra traversal and metadata cost is disclosed. Frozen LD `document.rs:1614` returns an allocated child Vec and omits raw bytes as structural children, including Body raw XML at `:1627`. The actual maxima walk at `:1770` carries depth/cycle summaries, not this byte equation, and has real map/pending allocation at `:1777`. The candidate does not relabel either as an existing byte-acquisition implementation. It requires real fallible reserve paths for any newly recoverable allocation failure. Actual raw storage also exists in frozen CC `content_control.rs:1312` and `:1322`, and Table `table.rs:277` and `:899`. Complete inclusion is explicitly not claimed. See candidate `CONTRACT.md:67`, `:69`, `:71` and `:78`.

Choice A is properly narrowed to actual existing pre-output fixed-record admissions: frozen R `revision.rs:2048` precedes its buffer allocation at `:2066`. LT `text.rs:6718` precedes the no-plan projection, while the earlier plan normalization at `:6704` is explicitly excluded. Choice C correctly identifies serialize-first circularity for a generic writer root. Neither is presented as a universal fallback. See candidate `CONTRACT.md:28`, `:30` and `:83`.

## Disposition

No finding blocks considering B as the bounded policy choice described. Root has not selected B. This review grants no source lease, numeric compatibility guarantee, complete acquisition/callable proof, runtime result or closure of the separate Field-sink priority issue. The candidate's explicit stops at `CONTRACT.md:75` through `:85` remain in force.

Source aliases above are exactly the immutable LD/LT/CC/R/Table paths in candidate `PINS.json`. No source, shared record, live tree, target, Rust execution, old controller/process or held worktree was accessed or modified. Only this review file was written. Review pass ends.
