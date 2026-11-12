# F-X296 actual reserve-error affected preflight, pass 2

Independent reviewer: cell_picture_review. Successor author: Root.

Verdict: 1 retained defect, 0 smells, 0 nits. RS1 is source-closed. RS2 remains open at the real duplicate-ID writer precondition. This is an affected review of the two RS1_RS2_ONLY patches and their affected control flow, not another whole K/R or F296 approval. No compiler, import/parser, operation, test, source adoption or runtime ran. Only this report was written.

## Retained defect

### D296-RS2, the now-real duplicate fixture is serialized as though its IDs were unique

Locations: `/private/tmp/s961-f296-reserve-source-preparation-2/relationship.rs:2049`, `/private/tmp/s961-f296-reserve-source-preparation-2/relationship.rs:2057`, `/private/tmp/s961-f296-reserve-source-preparation-2/relationship.rs:2063`, `/private/tmp/s961-f296-reserve-source-preparation-2/relationship.rs:2072`, `/private/tmp/s961-f296-reserve-source-preparation-2/relationship.rs:536`, `/private/tmp/s961-f296-reserve-source-preparation-2/relationship.rs:537`, `/private/tmp/s961-f296-reserve-source-preparation-2/relationship.rs:830`.

Direct items.push now correctly retains first.xml before a second rId1 duplicate.xml record. This fixes the first review's replacing-add_with_id premise. However, the immediately following unchanged to_xml().unwrap() at2057 calls validate_ids before any reserve probe. The actual validator returns OpcError::InvalidRelationship for this duplicate vector. The unwrap therefore cannot establish the assumed successful XML baseline, and both reserve lanes remain unreached under this source-defined setup. The later serialization unwraps retain the same invalid-duplicate premise because adding another ID does not remove rId1's duplicate.

Preserve the supported first-vector duplicate lookup contract and the existing duplicate-ID writer refusal while closing the finite fixtures/reference. A duplicate-ID model cannot be used as a successful unique-ID XML baseline. Keep meaningful first-result, complete state/next-allocation sequence and actual reserve-result assertions, with the correct writer outcome for each chosen fixture. Do not turn duplicate writer refusal into serialization success or drop the promised duplicate discriminator. This is retained RS2 control closure, not an observed test failure or a production allocator defect. No execution occurred.

## RS1 closure

Both observer signatures now explicitly use std::result::Result<(), std::collections::TryReserveError> at `/private/tmp/s961-f296-reserve-source-preparation-2/package.rs:4036` and `/private/tmp/s961-f296-reserve-source-preparation-2/relationship.rs:2031`. They therefore name the actual reserve-result type independently of the enclosing OPC Result<T> alias. No new signature, call argument, error conversion or public API was added. Zero additional findings in this affected type correction. Actual compilation remains pending.

## Other affected assessments

- 0 additional source-custody findings. All twelve supplied files authenticate. Both reviewed-before files equal the exact pass1 candidates. Both original before files equal the held worker files. Each full and affected patch exactly reproduces its successor from its declared before bytes.
- 0 additional ordinary-behavior or lifetime findings. The affected production reserve statements and test-only request/result transport are byte-identical to pass1. The only changed fixture construction is the explicit duplicate row. Full six-site/default/fallback scope inherits pass1's source assessment, with no new execution credit.
- 0 additional Source, OOXML or structure findings. Existing duplicate validation is unchanged and is precisely the RS2 blocker. No worker/source, parser, shipping API, module, flag, cache, allowance, cap or publication policy changed. Early simulated declines and the separately frozen oldL control remain intact.
- 0 additional test findings beyond RS2. Correct first-result setup is now present, but neither current source nor Root's reported standalone formatting supplies actual reserve/error/fallback outcomes. No runtime, allocation, physical memory, F295 budget or final F296 qualification is claimed.

## Exact custody

Successor HANDOFF SHA0ec7cea290472dfe8080a14c49b9575fcc70ca5f0410d864faac24f3299bfd8c. SOURCE.json SHAdc18ca1a9d6b5184a5c1599a6ed510f8aa9e08016639d4387bb645fc83ce3b05.

| Candidate | SHA256 | Affected patch SHA256 |
|---|---|---|
| package.rs |23506a1e3a13c18df7b188eb396f2fcb88c38a8c16a689fa65ff1a59a6d9a131|9dd41bdf4b6baaaaf3e797898ad88c71192184d45e1c31709278d72be671cf4c|
| relationship.rs |e02fe56ac44059f62644c8bafefcc5ac239f8bbb460d718d9c04c17420130a37|92ac6cae3540ff315f68047920859ca14707fec444e5318892a52181f7ee9238|

Reviewed-before hashes remain package1bc99e925387815d46d1c99e90cb28ce02a9eaf17ca3c1e245d1064a7b99f72d and relationshipe282b680b8915e1f641cc57b29ba07a8b600e2e5a96e1efce6584105ddaeb5f7. Original/worker-before hashes remain493c04f96c174e8e88d6a972c586b614338444c7f75f73ee0ac3d587a104f47a and0ce990ff99075ec5bd9574f1ea86b843ed281b7d86c9e4eac11c599b004d9f80. Pass1 report SHA497ffebf2693c4507071e89d634f3ba520495a6e32a63c68e7c29a2fa5c2171f remains unchanged.

Root reports private formatting0. This affected review did not execute or newly authenticate a formatter child. All compiler/runtime/control and original local/final obligations remain pending. F289 source stays frozen and was not reviewed or edited. The pass ends with this file. Any RS2 repair belongs to a separate normal author phase.
