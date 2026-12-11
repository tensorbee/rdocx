# F-X355 external lower client source pass 1

## Verdict

Defects: 0. Smells: 0. Nitpicks: 0.

The bounded retained client source conforms to the approved external lower client contract. This is an independent source assessment. I authored neither the client sources nor their normal design. All four clients remain UNCOMPILED and UNRUN. This review reports no observed compiler result or runtime assertion result.

## Source assessment

In `.claude/scratch/F-X355-external-lower-client-source-20261123/positive.rs`, imports at line3 use the actual public document module and root Result. The eight selected calls are present as actual calls, not signature declarations. The ordinary reader at line12 and scoped readers at lines64 and97 separately propagate both outer semantic and inner observation Results. Rows and groups select actual body items and locate actual targets. The match at line24 covers all four public target variants. No opaque source row, private origin, work state or provider certificate is constructed.

The session at positive.rs:30 borrows the real document, target and stable ancestor storage. The conservative slice borrow ends at line36 before finish consumes the session at line37. Pointer/length comparison checks only the specified returned-buffer reuse. The owned output is used after consumption. Fresh targets at lines41 and50 exercise separate nonempty finish and explicit drop, with document bytes checked after drop at line54. These uses match the retained public session signatures and ownership fields in D3255-3360.txt.

The grouped route at positive.rs:68 retains the source, document, body item, declarations, request Vec and ancestors for all returned-reference uses. The actual seven-input call at line78 consumes those real operands. Every returned target reference is compared to its request element, and every output-local range is checked and consumed at lines82-85. The separate compatibility scenario calls the actual true-None facade at line103 before its grouped empty-own comparison at line111. It does not substitute Some(empty) for the compatibility call or infer source authority from pointer equality.

The non-read route at positive.rs:124 parses the real plain fixture, selects its real table and supplies an actual public TableCell target. Both declaration variants use genuinely empty origin slices. Its baseline is the real public body-item writer at line129. Each scoped scenario creates one operation and keeps it through that scenario, with no loop restart or refusal reset. No private field, fabricated origin pair, new dependency, wrapper or product API is introduced.

Each negative has the intended later live use. In negative_conservative_borrow.rs:12 the conservative slice remains live through its use at line14 after the attempted consuming finish at line13. In negative_document_borrow.rs:11 the session retains the document borrow through its use at line13 after drop(document) at line12. In negative_request_borrow.rs:15 the returned target reference retains its actual request-storage lifetime through line19 after drop(requests) at line18. The public signatures support these intended borrow-check discriminators. No declaration-only refusal is assumed. Actual diagnostics must still establish these reasons after the positive compiles cleanly, as required by COMPILE-CASE-EXPECTATIONS.json.

All source paths in the preceding assessment are within `.claude/scratch/F-X355-external-lower-client-source-20261123/`. The cited line numbers are ordinary source inspection, not compiler diagnostics.

## Authentication and scope

Read the complete handoff, read account, expectations, caller closure, protection, static/auth/custody records and all four authored Rust files. Read the complete direct normal design and ended contract assessment, the public lib/crate Cargo imports, and all fifteen authorized D excerpts. Workspace Cargo and full D/T were opaque identity checks outside the named semantic extents. No imported callee or predecessor manifest was recursively expanded.

Authenticated all thirty-one packet members and all thirteen direct pins before and after assessment. Manifest SHA-256: `e54bbf1e85954962b1a74db930f218fde9cce252e0e4debd40f6b61d99e65b7b`. Independently reproduced all fifteen numbered excerpt equations against the pinned retained D and checked all eight authored call-line inventories. The adoption receipt is a historical read-time account, not independent telemetry or a promise that mutable shared records remain unchanged.

This review permits the next separately controlled Root phase to select matching reviewed library/dependency artifacts and obtain actual compiler evidence. It does not establish compilation feasibility, runtime success, canonical integration, core capture coverage, full46/seven API coverage, allocation/COW/Weak/lifetime/funding completion, Native/upper/package/Original, B1/B2, SemVer/F321 or formal/final acceptance.

No actual tree, target, executable or metadata artifact, Native/archive, held tree, controller/process/helper record or remote was queried. No compiler, Cargo, Rust parser, formatter, test or runtime ran. Only this review report was written. Review END.
