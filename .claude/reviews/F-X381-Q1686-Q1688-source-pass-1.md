# F-X381, Q1686 to Q1688 compiler repairs, source pass 1

**Reviewed**: Complete Source10 comments/document owned diffs against Source9, plus unchanged template and the actual Source9 failed CHECK evidence. Independent narrow applied-source review.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Custody and actual frontier

Authenticated all 23 manifest members by length and SHA-256. Manifest is `1081c52a56d5eaddd4809b75276665b235750d3d84c911bdb3fb7de4b9cc4665`, handover `e6e8bb0737a21070e964d405f2562c1aba60e3067a40079e16372b4324252886`. Frozen afterimages match the yielded F381 worker:

- comments.rs: `771b6b824c17d39963954e4e14fe8d43b9befc3662c79da24dd15155a9504ef9`.
- document.rs: `842358e6273e641d1b7ad7923e19006a9f57eec33047b2ea5e76965175f0a547`.
- template.rs: unchanged `426f39bc03fd7b89099b78befc2d553da99864257d6721a6ed1c0f4a2beab141`.

Compared the full maps, each has 7415 members and only comments.rs and document.rs change from Source9. Read caller closure, checks and progress acknowledgment under governing F381 plan399ff6/Q1634 and integrated F4079b38. Field/Python and configuration remain outside this repair.

Authenticated and read the actual Source9 execution manifest `9565d21402e12f4a92aa3e9f6ebf3af1849a35dcaa14b8f2606d659d7d49696f` and handover `dc028649b2d6635cd00c6e8f8a5f5661dc34e33e47ab56d8045d5bc82ee20c71`. The reached children are rustc0, cargo0 and CHECK101. Four primary rendered errors identify the missing row-edit helper, inaccessible private fixture from nested tests, and two incompatible Arc comparison operands. The two inner-test warnings have the same placement cause. LIB, catalogue and body execution are unvisited. No semantic RED or fresh compiled artifact follows.

The earlier Source9 source review did not catch these three callability defects. Its clean functional assessment is retained only for unchanged graph/policy/transaction logic, not as compilation evidence or as a continuing claim that Source9 had no callability defect.

No Cargo, runtime, helper execution, target probe, source/plan/scratch edit or held-worktree access occurred in this review. Source citations below bind the yielded Source10 worker. Frozen equivalents are in the named packet.

## Defects

None found in the narrow repairs.

## Smells

None found.

## Nitpicks

None.

## Q1686, restored production helper

The free `pub(crate)` function at comments.rs:4027 is byte-identical to Source8's actual saved helper, including its preexisting type-complexity annotation. It is at module scope, not inside the marker reader or an impl/test function. Its three operands and concrete return match the unchanged production call at field.rs:10969.

The caller still passes the actual namespace-closed selected XML row, its actual part namespace and the existing identity replacement map after owner relationship import. The restored helper parses that row's opening once, qualifies attributes through the reader resolver, selects only requested qualified local names, finds their actual value spans, copies the actual replacement bytes and sorts the existing edit triples. Its original parser/range failures and foreign-attribute exclusion remain. It does not create Source, infer correspondence, replay import or alter the finalizer. Restoring the exact old function removes the omitted symbol without adding an API or a new suppression.

## Q1687, actual Rust module membership

Read the actual surrounding braces, rather than relying on selector strings. The existing `#[cfg(test)] mod tests` begins at comments.rs:5941 and now ends at :9903. The previous test function ends before the two controls. `f407_parser_attribute_work_retains_failed_prefixes` at :9673 and `f407_common_selected_graph_keeps_none_scope_and_physical_alias_guards` at :9748 are direct children of that module. The private `multi_paragraph_threads` fixture at :8973 is in the same module and is callable there. `use super::*` supplies the same Root parser, work and graph operands.

Independently compared both moved function bodies with Source9, byte-identical. Fixed copied-byte expectations, active/inactive protocol, Some/None selection, aliases and every input/assertion remain. Independently compared the entire top-level BOM test tail with Source8, byte-identical. Its two functions now start after the tests-module closing brace at :9907 and :9942. There is no nested test declaration or fixture-visibility workaround in the repaired arrangement. The two requested `comments::tests::...` selectors now have source-valid membership, with actual positive catalogues still required.

## Q1688, borrowed retention operands

The retained map at document.rs:63855 holds the existing cloned Arc<Vec<u8>> snapshots. The only document edits at :63908 and :63913 compare each same held value through `bytes.as_ref().as_slice()`, yielding the byte-slice operand returned by `get_part`. Neither edit clones a Vec, creates a new snapshot or changes the retained part key, expected bytes, host/reopened assertion or custody lifetime. Formatter layout around the second macro is the only surrounding change.

## Applicability and limits

The complete diff contains exactly these repairs and preserves Source9's F407 common graph, selected reader, finalizer placement, older-error order, Source authority boundary, work owner and adopted T/S refusal/conditional-positive logic. Template bytes remain exact. The previous review of that unchanged functional composition remains applicable within this boundary. No additional correctness, OOXML, panic, ownership, work, structure or oracle defect was found in the narrow diff.

Source10 is still uncompiled and unqualified. Static symbol and brace inspection does not replace a fresh CHECK, LIB artifact and exact positive catalogues. No Source9 or Source8 execution is relabeled as Source10 GREEN. Affected runtime, original51 and new partners, installed composition, sensitivities, strict/scoped/full-working, LOCAL, HLD and every final rider remain due. This review ends without remediation or an execution grant.
