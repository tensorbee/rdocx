# F393 corrected R1 runtime review, pass 2

Defects: 0. Smells: 0. Nitpicks: 0.

The corrected packet establishes the intended bounded R1 before-state RED after all six common runs complete. These counts describe review findings, not successful implementation of F393. I authored earlier independent source/runtime reviews, but neither the test source nor Root's execution.

## Source and executable custody

Authenticated all 19 members against manifest `9f342e2f6b28258f90d57ea0aea1656fc2ec724659da9340ee3d94b3199dded7`, the reviewed 14-member correction against `58c79972`, and the original 18-member runtime against `b62cdfec`. The corrected runtime's 5567-input and 358-input rosters exactly equal the reviewed candidate rosters. Independently read all 5567 current private inputs and verified their byte hashes, lengths and executable modes. The compiled template is the reviewed `c624366143b48fd71f309ef2f1725d36dd03911ce0d4a97f95721d1b2b615c50`. SOURCE-PREPARATION records the same isolated source/target pair and exact e2f-to-c624 fixture transition (`.claude/scratch/F-X393-q414-R1-run-20261121/SOURCE-PREPARATION.json:2`). The earlier source assessment supplies the full inverse and original-source protection proof.

The raw compiler JSON contains successful build-finished, no compiler-message records, and the exact selected nonfresh Native LIB artifact. Its profile is opt1 with test/debug assertions enabled. Both the selected target executable and saved executable hash to `ddb41c255b6a06b915f1d4db2cabbfb4f2828593734941a0f4e119b153ad84e2`. Compiler65349 has terminal804e6a and exit0. Stderr contains ordinary Compiling/Finished progress, not diagnostics (`compile-result.json:2`, `compile.stderr:1` in that packet).

Catalogue51716e exits0 and lists the exact selector once. The body command addresses that saved executable, exact selector and private source cwd with one test thread. Body85b648 exits101 with one failed test and 1309 filtered tests (`catalogue-result.json:2`, `body-command.json:2`, `body.stdout:2` in the same packet). No compiler, test or candidate was executed during this review.

## Reached semantics and intended first failure

All six fresh disabled/enabled runs for 0/1/8 paragraphs report successful donor serialization, operation construction, inventory, parsing, evaluation and replay. Replay returns 17/65/401 bytes respectively. The real helper's model/no-section/cardinality/kind/Source premises precede those stages. Its byte/backing/held-state assertions and disarmed-observer check precede return. The caller prints common_pass only after both helper returns and their byte comparison (`.claude/scratch/F-X393-q414-R1-fixture-source-revision2-20261121/candidate-template.rs:6110`, `:6157`, `:6187`, `:6207`, `:6222`). Consequently the actual common_pass markers establish completion of these assertions for all six runs, rather than merely successful entry into replay (`.claude/scratch/F-X393-q414-R1-run-20261121/body.stderr:93`, `:186`, `:279`).

The sole panic follows all three common-pass markers. It is exactly the final count0 expected-zero carrier-attempt assertion at template6231, actual `[1, 0, 0, 0]` versus `[0, 0, 0, 0]` (`body.stderr:281` in that packet). This is the intended representation-carrier RED. The remaining final completed/bytes/distinct-backing assertions, and final count1/8 assertions, are individually unvisited. Their raw observations remain available without treating those later assertions as executed.

## Counter interpretation and limits

Independently parsed all six raw Rust Debug observation rows and matched every primitive field to ACTUAL-ROWS.json. Disabled rows are zero. Enabled attempts, successful repeats, completed carriers, equal-byte observations and distinct-backing observations agree, with no overflow. Actual enabled attempts are `[1,0,0,0]`, `[2,1,1,1]` and `[2,1,8,8]` (`body.stderr:92`, `:185`, `:278` in the runtime packet).

Physical totals correctly sum slots0/2/3, corresponding to C01/C02/C05. Slot1's C11 invokes the same from_source producer already observed at C01, so adding it would double count. The totals are 1 completed carrier/17 bytes, 4/209 and 18/1553. These are finite observed representation materializations, not aggregate allocator, Field-work debit, lower allowance or RSS measurements (`.claude/scratch/F-X393-q414-R1-fixture-source-revision2-20261121/candidate-template.rs:1681`, `:1756`, `:1890`, `:2186`).

The original Q414 cardinality failure remains a separate immutable source/runtime epoch. It did not reach replay or intended RED (`.claude/scratch/F-X393-replay-R1-run-20261121/body.stderr:45`). The corrected run qualifies this R1 before-state only. No fixed enum/product source, successful fixed result, mutation kill, LOCAL acceptance, PAGE causality or F362 provider success follows. Remaining F393 cases and scoped/full/final gates remain pending.
