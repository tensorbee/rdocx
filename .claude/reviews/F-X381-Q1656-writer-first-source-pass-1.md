# F-X381, Q1656 source-writer-first control, pass 1

Result: 0 defects, 0 smells, 0 nitpicks. Independent bounded test-disposition assessment, not fixed runtime qualification or a new full working review.

## Scope and authentication

Different author f407_changed_contract3 made this correction. I authored older tests and design work but not this Source8 change. Authenticated all15 members of MANIFEST8b4cd7942feeb587ecacca56a68990542a68a7a5c5d9ae5a6071edba1e527dcf and all172 members of actual successor5 EXECUTION-MANIFEST5d62734578a3e5189227a8b04b0b0df5193c395dd61a278a1835e39a39a48a15. Source8 document is7b0226f530abceb09c788d932deb9867b2218b935c6290e1c64aa5cef2305f59, progress763a4e1c. Actual worker7415/source355/configuration30 maps match.

Only document.rs differs between before/after7415 maps. Independently generated full reverse diff equals INVERSE.diff exactly and recovers Source7 document3b223d41. All other7414/source354/configuration30 and shipping code remain unchanged. Template39f8, the five other passing standalone functions, Native51/Python8, other root variants and ambiguity/importer negatives retain their bytes and obligations. Current Root399ff6 and historical worker1673 are explicitly distinguished in progress.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Actual source boundary

At packet `document.rs.after:64025-64031`, the original duplicate construction remains exactly: clone the actual first relationship and push it again. New assertions require exactly two equal entries with the fixed original ID rRoot. No expected ID or input fixture is learned or regenerated from runtime output.

At `OWNED.diff:13-46`, the control snapshots raw parts, complete per-owner relationship item vectors, package relationship vector, full default/override content-type maps and the original source serialization. It calls the actual package.write_to on a fresh empty Cursor, requires the concrete OpcError::InvalidRelationship and exact message invalid relationship XML, then checks empty output and all snapshots. Relationship order is retained inside each owner vector. It compares actual Relationship items, which already derive Debug/Clone/PartialEq at oxml-opc/src/relationship.rs135, rather than assuming Relationships itself implements equality. Content-type fields are existing String maps. write_to returns Result with unit success, so unwrap_err introduces no new Debug requirement or derive.

The expected frontier follows the real mandatory path. `crates/oxml-opc/src/package.rs:818-827` obtains zip_entries before constructing ZipWriter. zip_entries1133 calls serialize, serialize1353 calls validate_graph first, and validate_graph1393-1405 validates changed relationship sets. The pushed duplicate makes the set differ from its as-read items. Existing relationship.rs871-897 detects the duplicate ID and returns InvalidRelationship. Its existing error display is error.rs31-32. Thus failure precedes ZIP output, a new source Document or the importer. No writer, namespace, ownership or Source validation is bypassed.

The branch's continue at packet document.rs.after64075 completes only that source-writer control. The following source reopening and modern import remain unreachable for this input. Removing the old ambiguous importer-message match at OWNED.diff's final hunk is a correction to that unreachable expectation, not admission widening or evidence for a late importer refusal. All other original ambiguity controls remain unchanged and required.

## Actual predecessor and pending limits

Actual successor5 EXECUTION-HANDOVER.md7-13 records all16 started children ended, five standalone bodies passed and the root body failed101. Original51 interim catalogue/body was unvisited. Actual root markers complete fresh/equivalent/different-target/external/missing, then the common source package writer reports InvalidRelationship. That stream order alone does not identify an unprinted variant. The exact preserved duplicate construction and actual writer chain above establish why this particular source input must encounter that earlier error.

The corrected stage and its new full snapshots have not run. No destination/held import predicates, root-tail variants, importer-specific ambiguity, new fixed pass or final T/S result is credited from this source change. Author standalone formatting/diff checks remain static preparation only. Different runtime disposition and source-bound execution are still required, with installed8, Source/resource, sensitivities, coupled F407, HLD/scoped/full working/LOCAL and all final riders pending.

Only this review was written. No source/progress/helper changes, Cargo, runtime, formatter or target action occurred.

END
