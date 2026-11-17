# F-X375, semantic mutant design, pass 1

**Verdict**: 1 defect, 0 smells, 0 nitpicks. All eleven proposed edits are statically meaningful shipping-code regressions with plausible Rust types. M9's declared deciding assertion needs correction to its earlier reachable semantic assertion. No mutant was applied, compiled or killed.

Independent assessment of the INT-authored frozen proposal only. The reviewer authored neither this proposal nor Source6/7. Read HANDOVER first, the complete mutant metadata, exact affected helper/setter regions, selected tests/helpers/classifier and approved ten-category mutation contract. Only this canonical review was written. No source, test, fixture, packet or controller changed. No project/controller import, AST execution, Cargo, test/control, formatter, runtime, process/target probe, cleanup, status, approval or Git mutation occurred. In-memory literal byte replacement/hash comparison is metadata analysis only.

Packet-relative citations refer to `.claude/scratch/S96.1-restart-20261116-1/F375-mutant-proposal1/`. Reference line numbers are Source7 Native line numbers.

## Defects

### D1, M9 names a later assertion which its earlier raw-order assertion prevents reaching

`MUTANTS.json:218` declares serialized raw/control token order as the deciding assertion. The corresponding combined serializer assertion is `REFERENCE-Native.rs.txt:4304`. M9 reverses raw boundary sorting while retaining stable order within each boundary. On the selected deliberately interleaved fixture, right raw entries therefore precede left raw entries after removal. Positions still all become0, so the position assertion at `REFERENCE-Native.rs.txt:4278` passes. The raw vector assertion at `REFERENCE-Native.rs.txt:4279` then necessarily fails: actual order is right0/right1/left0/left1, while its literal expected vector is left0/left1/right0/right1 at `:4285`. Control and combined serialized-order checks are later and remain unreached in this schedule.

Recommend changing only the candidate metadata to identify the actual first semantic assertion, `F375 coalescing uses boundary sequence, not interleaved storage`, with its exact source citation. Keep the shipping mutation, test and all expectations unchanged. A future actual101 must be attributed to the real raw-order failure and must not be reported as an executed combined serializer/control assertion. The candidate still covers the approved reversed-coalesced-order category. This defect is assertion qualification metadata, not a defect in the reviewed product repair.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Exact byte scope and type plausibility

Manifest SHA256 independently matches `7daedf564d63f9734815597718b099563b88f548f4e220ece3b0cf666f1b229d`. All3manifest members match their actual hash/size/fullmode/mtime records. The complete inert Native reference hashes `e69dcadb9dd9e746720eefe04adeac7d46e806979b10526cce951b18a4d4bf7f`, the reviewed Source7 baseline.

Each region start and whole region hash matches exactly one newline-bounded reference interval: remove bytes41035..41951, omission78121..81779, span81892..85580. Applying only the literal region edits in memory reproduces every declared after-region and complete mutant hash. Replacement counts match all declared cardinalities: M1one, M2one+one, M3two, M4one, M5one, M6one, M7one, M8one, M9one, M10two and M11one+one. No edit reaches a test, fixture or assertion.

The candidate expressions use existing concrete types and operations. M3 reads row.cells.len while mutating disjoint raw/control fields, before the actual cell removal. It exempts BOTH old terminal raw and control positions, rather than moving one carrier accidentally. M7's subtract0 and M8's0*left_raw_count remain typed usize operations with changed semantics. M9 uses the existing standard Reverse key. M11 clones the candidate row into the separate original table after a successful removal. The candidate row borrow is from the independent cloned candidate, not self.inner, so that early publication is type-plausible. These observations are not compiler acceptance, lint acceptance or proof that a toolchain will execute an assertion.

## Per-candidate semantic discrimination

All reachability reasoning below is conditional on genuine fixed-positive admission and execution of the selected test, which remain unproved here. The controlled setter helper first checks grammar and then calls the actual public setter before its exact coordinates assertion at `REFERENCE-Native.rs.txt:3890`.

| Candidate | Real changed behavior and reachable discriminator |
| --- | --- |
| M1 | Direct cell removal bypasses both boundary updates in span growth. The controlled span schedule in the named test reaches wrong post-setter control coordinates at `:3890`, before later raw payload/order checks. This is a genuine raw-span-removal regression. |
| M2 | Both omission removal branches bypass the helper. The leading controlled schedule reaches wrong rebased control coordinates at `:3890`. The first failure prevents claiming the later trailing schedule executed in that same failing invocation. |
| M3 | Both old terminal carriers stay at old cell count after span removal. The terminal control expected at2 remains3 in the controlled span schedule, discriminating at `:3890`. This covers missing terminal shift without claiming later terminal serialization executed. |
| M4 | Span restoration uses the after-children policy. Growth remains fixed, but the inverse controlled span schedule leaves following controls at the old boundary, failing restoration coordinates at `:3890`. |
| M5 | Trailing restoration uses the after-children policy. The leading controlled schedule is unchanged. The trailing schedule reaches the inverse restoration with terminal controls unmoved, failing `:3890`. |
| M6 | Leading restoration uses the before-children policy. Its initial boundary controls shift rather than remain before the restored cell, failing the inverse leading schedule at `:3890`. |
| M7 | Only control position rebasing is removed. Raw order and raw positions still pass in the helper fixture. The first right control retains position1 instead of0, failing the exact pair assertion at `:4289`. |
| M8 | Right raw-before ordinals lose the left raw count. Positions and raw vector remain fixed. The first right control has ordinal1 instead of3, failing the exact pair assertion at `:4289`. |
| M9 | Reverse raw sorting places the right boundary before the left after coalescing. The raw vector assertion at `:4279` discriminates. See D1 for the unreachable declared serializer assertion. |
| M10 | Both omissions accept finite paragraph properties through the true classifier policy at `:1012`. The existing Right-aligned empty leading cell at `:4792` becomes admissible, so the actual omission returns Ok and unwrap_err at `:4801` fails. The unchanged earlier partial-span refusal still precedes it. This is the intended widened strict-omission regression, not a new F293 inventory or executed trailing result. |
| M11 | After the first empty edge cell is removed, the original row is published immediately. The next whitespace cell retains the old nonempty refusal. Exact error comparison passes and the table equality at `:4369` fails. The original error stays meaningful, unlike a mutation which only publishes after successful validation. The leading first failure leaves the trailing iteration unreached. |

These eleven candidates cover the ten approved categories, splitting the span/trailing restoration tie category into M4/M5. M2, M3, M10 and M11 each modify both named production sites, but a single selected101 is one killed candidate and does not independently prove both branches ran.

## Qualification boundary

The proposal's false compiled/killed/source_applied fields remain honest. Earlier static product and formatting-applicability reviews supply no fixed GREEN. Actual fixed positive membership must precede mutations. Exact fresh source catalogs/restoration mtimes, exclusive writer/target authority, source/artifact association, archived prior unions, actual compiler/profile/listing/wait/error evidence and restoration between candidates require the separate controller review and execution grant. Compile/setup failure is not a semantic kill. A surviving mutant or unexpected assertion frontier requires factual classification before further work. Installed bindings, all original scoped and final obligations remain due. Review ends and control returns to INT.
