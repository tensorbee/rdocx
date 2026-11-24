# F-X355 canonical API inventory contract pass 1

**Reviewed**: Independent finite declaration and consumer-inventory assessment of the16-member normal packet `.claude/scratch/F-X355-canonical-api-inventory-design-20261123`. No implementation microscope or source approval.
**Verdict**: 0 defects, 0 smells, 1 nitpick.

## Defects

None.

## Smells

None.

## Nitpicks

### N1, client source line count is described as an assertion count

`.claude/scratch/F-X355-canonical-api-inventory-design-20261123/PROPOSAL.md:23` says “All154 positive assertions”. The actual directly pinned lower client `.claude/scratch/F-X355-external-lower-client-compile1-20261123/positive.rs:1` is154 source lines and contains20 assertion macro sites, some reached inside loops.154 is the line count, not a static assertion count or measured runtime count. The explicitly pinned earlier compilation handoff repeats this wording at `.claude/scratch/F-X355-external-lower-client-compile1-20261123/HND.md:7`. Preserve that sealed historical evidence and correct the current description through a separately retained revision or supplement. Say that all assertions in the154-line positive client remain unrun. This does not invalidate the successful metadata compilation or imply any assertion executed.

## Declaration equations checked

Authenticated the supplied manifest SHA-256 `6af7ac87e91e851ff045fbd2647e12599a0acb4d01ca31db920a582e509f5a7f`, all16 members and all31 explicitly pinned ordinary inputs before and after assessment. No recursive pin expansion occurred.

Independently enumerated the public fn declarations within the one exact ScopedWordOperation impl in each frozen document image. The canonical impl runs from6079 through8740 and contains45 public methods. The prototype impl runs from7099 through9890 and contains48. Reproduced every roster signature, source line and immediate attribute/comment sequence against the frozen images. All45 shared signatures are byte-text identical. No shared method is removed or changed. Exactly three additions are source_document_with_paragraph_source_roots, source_model_paragraph_from_read_with_root_declarations and source_model_paragraph_with_root_declarations. This is a declaration comparison, with existing method-body behavior outside scope. See packet CANONICAL-SIGNATURES.json:1, PROTOTYPE-SIGNATURES.json:1 and METHOD-EQUATIONS.json:1.

The separately owned ScopedWordSource::as_bytes declaration is present at canonical5764 and prototype6784 with the same public borrowed-slice signature. Thus the explicitly selected bridge category is46 canonical declarations and49 prototype declarations across those two owners. It is not46 or49 methods on ScopedWordOperation. The HLD excerpt at5840 does not itself spell out this category, so the proposal correctly selects an explicit interpretation for subsequent inventory work rather than claiming the HLD already defines it. The7 retained model accessors form a separate disjoint owner-qualified category. Reproduced all seven actual public signatures, immediate attributes and owner impl declarations from their four canonical images. Borrowing iterator results and the optional stored paragraph are retained. See packet SOURCE-AS-BYTES.txt:1, ACCESSOR-SIGNATURES.json:1 and HLD-EXCERPTS.txt:1.

Independently checked all108 numbered selected-public excerpt lines and all4 Source accessor excerpt lines against their actual frozen source lines. All eight selected public methods are absent as public declarations in the canonical document image and present in the prototype. Their actual selected-client callsite citations match. Exactly3 are operation-owner additions and5 belong to the other named owners. The selected three public types, four enum variants, private tuple aliases, grouped borrowed payload and session/returned-target lifetimes agree with those declarations. Both supplied lib images are byte-identical and expose pub mod document at10, with no new crate-root reexport. This establishes the described public module path, not final canonical availability. See packet SELECTED-MATRIX.json:1 and SELECTED-PUBLIC-EXCERPTS.txt:1.

Reproduced the complete53-row consumer set as45 operation methods, separate Source::as_bytes and7 retained model accessors, normalizing the accessor owner formatting for comparison. Every row explicitly retains full inventory compilation as pending. Literal selected-client occurrences do not grant coverage to omitted operations. The prototype additions are not arithmetically substituted for the complete governing client. See packet FULL-CONSUMER-MATRIX.json:1.

## Compilation evidence and limits

Read both ended independent compilation reports, both complete ordinary handoffs, positive command/result/batch records, empty positive streams and the lower positive source. The recorded actual positives use metadata-only rustc and exit0 with empty diagnostics. The lower batch records the three intended E0505 outcomes. The earlier independent lower compilation report assesses those actual diagnostic spans. This inventory assessment consumes that ended report and finite ordinary records, without repeating its artifact/source-guard audit or rerunning the compiler. The separate core compile is correctly excluded from the document bridge and retained-accessor counts.

The proposal retains full46/seven client compilation, prototype final-source inventory, all runtime assertion cases, canonical integration, allocator/COW/Weak/lifetime/funding, Native/upper/package, B1/B2, three-host SemVer, release classification and formal/final gates as open. Successful selected-client metadata compilation supplies none of those by implication. Apart from N1, no coverage inflation or incompatible signature conclusion was found. Correct N1 separately before treating this pass as the requested zero-nitpick inventory assessment.

## Read account and exclusions

Read repository guidance, workflow and review rules, the governing plan's initial contract/spec/test/HLD sections, exact F355 pending rows and latest progress notes. The sprint branch is sprint/s96.1 and its existing dirty changes were preserved. F355 remains draft/pending, so this is the assigned finite design assessment and does not claim an implementation microscope.

Read the complete normal handoff/proposal/read account and finite inventories. Mechanically traversed frozen source text only to enumerate public declarations, owner extents and attributes. No function-body or callee semantic analysis occurred. All actual artifact paths inside ordinary command JSON remained inert text. No artifact path was queried, statted, opened, hashed, copied or invoked. No actual tree, target, executable, Native/archive, held worktree, old helper/controller/process record, compiler, parser, formatter, test or network was accessed or run.

An initial combined guidance output and an initial broad plan search were truncated. Subsequent bounded reads supplied the relevant instructions and contract sections. No truncated output is credited as a full read. An initial local set-comparison assertion assumed uniform owner string formatting and failed. Normalizing the existing impl-owner strings reproduced all53 expected rows, with no packet change or finding. Only this review report is written. Review END.
