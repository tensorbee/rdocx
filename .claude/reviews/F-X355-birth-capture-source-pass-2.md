# F355 birth capture source pass 2, Q563

Defects: 0. Smells: 0. Nitpicks: 0.

## Scope and independence

Independent finite source assessment of Template's ended Q563 remediation. I authored the preceding source pass and its S1 finding, not these diagnostic/fixed images or the new test. Retain the original pass1 at zero defects, one smell and zero nitpicks. This pass assesses the selected correction and protected behavior, without independently reapproving adjacent authoring or claiming runtime qualification.

Read core-growth-source/HND first, the complete diagnostic/fixed change, before image, source proof, all rosters, directional patches, the preceding source report and Root's selected Q563 growth/failure frontier. Governing policy: `.claude/plans/F-X355-design.md:690`, especially `:697`, `:699`, `:701`, with matching F346 selection at `.claude/plans/F-X346-design.md:379`.

Packet root is `.claude/scratch/F-X346-parser-positions-feasibility-20261122/core-growth-source/`. Below, F and D denote its complete raw_xml.fixed.rs and raw_xml.diagnostic.rs respectively.

## Authentication and exact scope

All14 packet members authenticate against manifest `ead4fddbded2911d3972f8c3a32d2b4b6c896bbd471e36a27ec99fe69874a3f6`. Before is the exact earlier prepared84c69928 image. Diagnostic is43891 bytes, `9889cf5d178ea103ff6f78169df534fc9423b9f5879a92f95ee9d28877f50ce7`. Fixed is44342 bytes, `621dfd8210f9d7d8f67ed15a246694cb6afabe9bb073f3871157645d1f4bc98e`, and is byte-identical to the expressly authorized private-tree core file.

All three retained rosters contain5567 matching path/mode memberships. Diagnostic and fixed differ from before only in core raw_xml.rs, preserving the other5566 row identities. Before/diagnostic rosters are literal reconstructed source compositions, not actual execution epochs. No new whole-tree read or execution is attributed to those records. Sources: packet MANIFEST.json:1, TREE.before.json:1, TREE.diagnostic.json:1, TREE.fixed.json:1 and HND.md:20.

In-memory application of all six directional patches exactly reconstructs their named complete destination images. The entire prior thirteen-test tail is byte-identical in both successors. Both have14 test attributes, with the same new test and test-observer suffix byte-identical between diagnostic and fixed. Sources: packet SOURCE-PROOF.json:1, before-to-diagnostic.patch:1 and diagnostic-to-fixed.patch:1.

## S1 correction and representable final growth

The fixed collector introduces only one private requested_goal scalar, initialized0 at `F:253` and `F:270`. It records a goal only after successful actual reservation at `F:330`. Allocator capacity remains separately authoritative for deciding whether growth is needed at `F:317`; sufficient capacity performs no request and does not reset the last request.

Required count remains checked len+1 with element-width/isize validation before requesting storage at `F:307`. The maximum representable count is floor(isizeMAX/row_size). Checked doubling overflow selects that maximum, and otherwise doubling is clamped to it. Goal is max(required,clamped_double) at `F:318` through `F:322`. Since required already passed its representability check, goal stays representable without falsely rejecting a valid required count merely because speculative doubling overflowed.

Additional remains goal-len, not a capacity passed as an additional amount, at `F:328`. Goal is never below required, so subtraction is valid. Success alone updates requested_goal. Allocation failure keeps the existing payload-free OutOfMemory mapping and birth Pending behavior. No old legacy collector or semantic output growth policy changes.

For ordinary unsaturated growth, successive requests at least double. The final representable-maximum request is deliberately allowed to be less than a doubling, as the selected contract requires. The request policy removes S1's one-row-request sequence without claiming that actual allocator capacity equals the requested goal, that movement occurred or that every Rust allocation is recoverable.

The larger speculative request can fail where a one-row request might fit. Root explicitly selected this frontier at `.claude/plans/F-X355-design.md:699`. It remains new birth Allocation Pending, while old capture and mandatory legacy work continue and reached old errors keep priority. No new quota/input credit or old ledger refusal is introduced. The scalar/storage and actual allocator peak costs remain real.

## Genuine common diagnostic and fixture limits

Diagnostic reserve_piece retains required as its actual next-row goal at `D:315`. Its only additional behavior is the same cfg(test) request observation and fixture used by fixed. Fixed and diagnostic observe only the actual needed-reservation branch. The enabled check precedes observation arguments, and the hook writes only its own test TLS vector. It does not assign producer refusal/budget fields or influence the reservation decision. Sources: `F:323`, `D:316` and their tests module BIRTH_GROWTH_REQUESTS helpers.

The new birth_capture_growth_requests_are_amortized_for_normalized_closing_gaps test captures a real1024-child `<x></x >` input through the public added capture function. It checks normalized bytes, consumed window, tail, legacy/birth equality, copied-piece bytes and actual nonmergeable-piece population before checking the observed requests. The same assertions require multiple genuine requests, valid required/goal relations, successive doubling for this small fixture and a bounded sum of goals. Source: `F:518` and the byte-identical D test.

The fixture does not test the representable-maximum saturation branch. That branch is assessed here by the checked arithmetic/source invariants, not an invented runtime receipt. The fixture also does not force allocation failure or measure allocator movement/peak. Observer storage is test overhead. A diagnostic failure and fixed success remain expectations until actual bodies run on separately authenticated source/artifact epochs.

The earlier seeded-Pending test remains unchanged and continues to cover state/dispatch priority only. It is not genuine allocator/refusal-producer coverage. All original plain/mapped payload/error/EOF tests and four prior birth controls remain unchanged.

## Retained disposition and activity

S1 is resolved in the fixed source at this bounded code-assessment scope. No new defect, smell or nitpick is established. Prior same-loop, independent-view, old EOF/error/legacy preservation assessment is reused for the byte-protected code, without a repeated whole-prototype approval. Source typing, strict lint, compilation, discovery and all body outcomes remain unproved. F353 generic capture, lower producer/consumer handbacks, funding and full F355/F346/provider/formal/final gates remain open.

Read ordinary source. No source or shared record was changed. Only this report was written after confirming its path absent and untracked. Direct metadata hashes, image/roster comparisons and in-memory patch reconstruction were used. No Cargo, runtime/test execution, target, saved helper/script, project import, controller, process record, probe, held tree or stopped alias task was accessed. End review without remediation.
