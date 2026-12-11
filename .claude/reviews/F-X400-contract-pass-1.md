# F-X400 contract closure, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Reviewed contract and actual source

Independent first assessment of the sole draft `.claude/plans/F-X400-design.md`, SHA `e5cc6f0ed698bbe022bf0f13fcf0f32ae67f0454eefbf1b094f60627f1a6b2a5`. Root authored the plan. I authored the preceding causal review but did not author this mechanism or change its source. Current canonical branch is sprint/s96.1. F400 remains pending and unclaimed at `docs/sprints/CURRENT_SPRINT.md:140` and `docs/sprints/BACKLOG.md:1000`. HLD14 separately registers Q1296 at `docs/hld/14-development-backlog.md:16916`. Draft status and every implementation checkbox remain uncompleted.

The plan's concrete correction at `.claude/plans/F-X400-design.md:22` is callable at the actual unchanged adapter. `crates/rdocx-oxml/src/document.rs:11233` performs mandatory admission before the Start-root branch. Its successful `word_prefixes_at` result at line11241 already contains decoded encoded entries for all actual root declarations. `crates/rdocx-oxml/src/numbering.rs:667` supplies the existing concrete namespace_bindings conversion from those entries to owned URI pairs. It does not open another reader, infer bindings from bare names or decode the root a second time. Replacing the self-relative local override result preserves the actual rich prefix vector, root event, reader, consumer argument and existing downstream None observation wrapper.

The removed second declaration traversal is redundant for this already successful same root and immutable declarations. Required XML/declaration errors remain in existing admission and the first actual prefix traversal. No new fallible semantic check is inserted ahead of those errors. The helper allocates an owned namespace vector and strings, rather than claiming allocation-free transport or new Source permission.

## Preservation and ordinary publication closure

The mechanism repairs the precise loss documented in `.claude/reviews/F-X399-fixed4-roundtrip-frontier-pass-1.md`. Complete actual root owner bindings reach `document.rs:11293`, then existing `text.rs:30942` separates only declarations genuinely retained on the physical root. Unknown children are closed with actual external bindings at `document.rs:11625` and `text.rs:31530`. This preserves their namespace meaning when the ordinary writer emits canonical names. The plan correctly allows required closure declarations to be added while keeping opaque payload, child order and values protected. It does not require byte equality that would prevent this preservation correction.

The existing ordinary section path at `document.rs:12735` selects canonical Word and relationship names at lines12806 and12824. The proposed test parent matches those actual generated names instead of binding the entire parent to a foreign w namespace. A1/A2 and matrix rows at plan lines56 through68 require independent exact reference vectors and expanded foreign names after ordinary reopen, including zero/many, child shadow and sibling restoration. Root attributes and empty-root behavior are explicitly separate controls. Nothing changes shared closure helpers, strict section validation or existing reference semantics.

Strict refusal is correctly distinguished from ordinary omission at plan line45. The plan requires specific class/cause and a valid partner for missing/foreign/unqualified IDs, invalid type and malformed XML, rather than accepting arbitrary Err. Existing `document.rs:11234` and `:11235` remain before construction. No unchecked malformed input is admitted to make the regression pass.

## Actual public consumer and test carriers

The public, doc-hidden `Document::replace_section_properties_xml` exists at `crates/rdocx/src/document.rs:41434`. It invokes this exact checked adapter at line41439, validates actual header/footer kind, mode, content type and target before staging at lines41440 through41468, and mutates only a cloned candidate at line41479. Reopen succeeds before commit at lines41497 through41498. The plan preserves those existing package and atomicity boundaries, not merely lower-model equality.

The named existing fx211 carrier exists at `crates/rdocx/src/document.rs:80286`. It already creates an actual header owner, captures a pre-operation package, checks several invalid replacements leave bytes unchanged, then checks unrelated paragraph/header text, opaque output and package reopen. The proposed separate declarations-only subcase is meaningful: the original carrier has an opaque root attribute and a child-local x declaration, so it does not itself discriminate the missing inherited foreign-w owner context. The new subcase must retain the existing real package relationship rather than inventing a decoy owned part. A4 and the Native matrix at plan lines59 and70 require that contrast without a new public API or test binary.

Exact checked-section call search finds one production Native call at document41439, existing lower tests and a layout test at `crates/rdocx-layout/src/engine.rs:40105`. Other same-named paragraph/run/table APIs are distinct and are outside this correction. The consumer inventory requirement at plan line37 remains appropriate before implementation.

## Ownership, hash applicability and remaining work

The lease split at plan line50 leaves F399's PPr, styles and integration carrier unchanged. F400 owns a separate worktree and existing lower/Native document test files, with the compiler lane serialized. HLD04/12/14 are an explicit current-intent work list. F399 acceptance remains failed until actual post-integration composition, not silently weakened or folded into this story. No formal dependency or provider completion is invented.

The hash section at plan line104 requires actual route inventory before the behavior commit and retains all 49 immutable baselines. The current harness has seven generated samples and seven observations each at `scripts/hash_harness.py:33` through `:49`. A direct source search finds no checked-section construction or replacement call in the current sample examples, but that limited static observation is not a completed transitive generator inventory or final zero-delta proof. Actual source identities, affected routes and any unexpected integrated deltas still require the specified reconciliation. No baseline/output or harness operation occurred here.

The contract is semantically closed for this bounded adapter correction. Approval and claim remain Root's workflow decisions. Actual OLD/FIXED lower and Native qualification, isolated sensitivity/restoration, HLD implementation, scoped checks, independent working microscope, F399 integration composition and all named full/hash/Word/schema/installed riders remain unperformed. This report supplies no implementation or runtime authority.

Only this report was written. No source/test/plan edit, compiler, target, UI, held-tree or stopped-work operation occurred.

END. Review lease released.
