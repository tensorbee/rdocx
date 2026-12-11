# F-X349 design contract pass 1

## Verdict and recommended disposition

0 defects, 0 smells, 0 nitpicks. Recommend INT approve the bounded design contract for implementation, retaining the sprint's all-design barrier and every named acceptance obligation. This review does not change plan status or approve a completed implementation.

The design has concrete behavior decisions and an implementable route through existing APIs. Its remaining draft discussion does not identify an unanswered product choice. The representative ordinary evidence establishes feasibility beyond the earlier unbuilt prototype. Remaining full-state, reader, mutation, consumer and risk qualification is implementation and final acceptance work, not a reason to invent a design finding.

## Contract and API assessment

The plan defines exact field-only output for all three special kinds, literal U+2011 behavior, ordinary Run compatibility, intentional field-consumer changes and no new public API. It separately specifies scalar assignment and clearing, typed provenance replacement, locked-child refusal and preservation of unrelated source. This agrees with HLD10's existing code policy and its explicit current projection omission. See .claude/plans/F-X349-design.md:19, :21 and :70, and docs/hld/10-bindings-spec.md:5354.

The private helper signatures and seven field call sites are concrete. The nine owner computations cover ingress, typed cache publication, normalization comparisons and nested source selection. Ordinary extraction is explicitly separate, including the simple-field source replay that otherwise drops the characters again. Existing set_cached_runs, cached_result_owner_projection, normalize_cached_result_owner, cached_fields_in_source_order, cached_field_mut and refresh_cached_field_projection provide the proposed operations. The immutable and mutable child accessors both select ordered children through accepted run paths and actual Field slots, rather than unrelated paragraph ordinals. See .claude/plans/F-X349-design.md:35, :39, :52 and :66, and crates/rdocx-oxml/src/text.rs:6485, :6670, :6722, :7699, :7756 and :7818.

Optional exporter preparation is bounded by a stated depth ceiling and existing admission guards, clones the root once, retains explicit parent authority and checks the complete selected display before use. It distinguishes accepted ordered ownership, authoritative nonordered typed caches and original semantic fallback. The design explicitly forbids revival of raw physical source after authority failure, guessing special kind from a scalar, unwrapped DeletedText resurrection and mutation by read-only export. No speculative public API is needed to implement those rules. See .claude/plans/F-X349-design.md:76 through :88. The isolated emitter implements the representative preparation route in existing code at /private/tmp/s961-f349-field-text-source1/crates/rdocx-html/src/emitter.rs:430.

Q353 closes the independent simple ingress omission without broadening explicit start/end parsing. Q354 corrects an optional typed-cache expectation without changing the scalar or source assertions. Q355 and Q356 retain marked pieces and structural hyperlinks until paragraph rendering. Their requirements preserve the existing delimiter and hyperlink policies rather than replace the unreduced expectations. See .claude/plans/F-X349-design.md:156, :163, :174 and :181, plus .claude/reviews/F-X349-field-text-correction-pass-1.md:3 and .claude/reviews/F-X349-markdown-composition-pass-2.md:3.

## Coverage, dependency and evidence

A1 to A7 retain special versus literal inputs, simple/complex and nested forms, owner publication and precedence, held/fresh/save-reopen observations, visibility, ordinary compatibility, meaningful compiled mutants and unchanged hash baselines. The consumer list names lower caches, Native text and visibility, layout, field evaluation/reference graphs, comparison, RTF, EPUB, ODT, bindings and CLI. Source inspection confirms the cited RTF/EPUB/ODT projected-text consumers and layout/comparison segment readers exist. See .claude/plans/F-X349-design.md:95 through :115, crates/rdocx/src/rtf.rs:1233, crates/rdocx/src/epub.rs:1867, crates/rdocx/src/odt.rs:485, :900 and :1675, crates/rdocx-layout/src/engine.rs:13578 and crates/rdocx/src/comparison.rs:8905.

F337 is an approved contract with an explicitly approved genuine LOCAL provider gate and retained final rider debt. BACKLOG marks it done. F349's plan requires repinning the actual consumer Base, and its own acceptance retains the original composition body, exact seven-case guard, both readers and separate tab evidence. The provider does not waive F349's projection loss or promote local results to final qualification. See .claude/plans/F-X337-design.md:307, :309 and :334, docs/sprints/BACKLOG.md:919, and .claude/plans/F-X349-design.md:29 and :110.

Read the actual retained lower baseline failure, corrected lower pass, focused HTML output, Native visibility/reopen output, composition output, exact guard output and Q356 complex-link output. The baseline fails at the missing simple-field U+2011. The corrected lower table passes. The retained HTML output names four passing focused tests. Native and the original composition/guard entrypoints pass. The complex ordered link example outputs escaped literal exclamation followed by the relationship-backed link. These are bounded retained observations, not executions by this reviewer. See .claude/scratch/F-X349-current-api-20261120/lower-v2-result.json:1, base-v2-body.stderr:2, green-v2-body.stdout:2, q356-html-body.stdout:2, q356-fx349_public_field_text_visibility_and_reopen.stdout:2, q356-markdown_adjacent_code_runs_read_as_written.stdout:2, q356-markdown_code_special_characters_keep_exact_written_text.stdout:2 and q356-complex-after.stdout:1.

The imported simple-field inner hyperlink loss is separately assigned to F-X395. The actual current accepted projection discards that inner hyperlink metadata while copying result runs. It is not repaired by the Q356 complex-link success, and simple-form acceptance must not be silently waived. Its separate pending design and sprint acceptance remain explicit. See crates/rdocx-oxml/src/text.rs:18650, docs/sprints/BACKLOG.md:995 and :3028, and .claude/scratch/F-X349-current-api-20261120/q356-complex-after-result.json:8. This preexisting adjacent defect does not require broadening F349's field-character repair or inventing a new provider API.

## Pending implementation and final acceptance

The remaining obligations include the complete 23-state/current-owner matrix, mixed accepted/deleted and nested content, invalid/refused fallback atomicity, scalar publication and clearing, held/fresh readers, exact tabs, both pinned readers, meaningful mutants and restoration, all named consumers, qualified work/copy measurements, scoped verification and independent implementation microscope. The counters establish their named observations, not every internal clone or allocator cost. No performance improvement is claimed by this contract. See .claude/plans/F-X349-design.md:88, :109 through :119 and :136.

The risk section and HLD impact retain deterministic rendered baselines, parser/source and sequence preservation, SemVer review, integrated binding/WASM/package/native qualification and the bounded HLD10 changes. No baseline update, public addition or unrelated parser expansion is authorized. Current evidence should be reconciled into the sole plan when INT changes its status, preserving historical failures and the distinction between representative feasibility and acceptance. See .claude/plans/F-X349-design.md:119, :123 and :140.

## Counts and review boundary

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The reviewer did not author the plan or prototype. This was read-only contract and source inspection, with no builds, candidate execution, process probes or held-worktree access. Only this report was written. Review ended without remediation or status changes.
