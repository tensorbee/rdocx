# F-X374, Q1642 temporary caller witness, pass 1

Result: 0 defects, 0 smells, 0 nitpicks. This is a bounded independent diagnostic-source assessment, not a causal repair or runtime qualification.

## Identity and preservation

Author f401 made this successor. I authored earlier F374 work and assessed Source1, but did not author these caller witnesses. Authenticated all21 members of MANIFESTf00ad33d2c8ef48c4a4fb5cfc4c46bf600657547190f770bb1cd14654d729433. Lower afterimage78f91934b063986c9786a2e0e5319937a1bbefbe789e2b206eb08acb20c1deda matches the packet and current worker. Current355 source and30 configuration guards match. Before/after7333 and355 maps change only lower document.rs, while Native24/configuration30 remain exact.

Independently applied OWNED.diff in memory to the complete beforeimage and INVERSE.diff to the complete afterimage. Both match exactly, with inverse restoring bd227683. Applied cumulative MUST-REMOVE.diff in memory and obtained the full original aaf625851bfd0967ade09fbd2b0d7c26594752ffb0940e0e10218a1451a7f754, with no witness environment key remaining. No source file was patched during assessment.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Exact diagnostic change

`OWNED.diff:7-8`,30-31 and38-40 add cfg_attr(debug_assertions, track_caller) only to capture, read_bytes and copy_bytes. Existing direct calls and their fallible/measurement order remain unchanged. At lower-document.AFTER.rs3639-3671, read_bytes still records source-byte reads before capture, and copy_bytes still captures before recording successful copied bytes. The tracked calls propagate the location through those three concrete methods. A nontracked higher wrapper can still be the reported direct site, so a line is not automatically complete logical owner provenance.

`OWNED.diff:13-25` retains the original requested/left/spent/mode operands in the existing failed checked_sub arm, adding only Location::caller().line() as the fifth numeric field. The same cfg(debug_assertions) and exact explicit body environment value1 gates apply. It emits no filename, function name, address, XML, package value or Source. No allocation account, limit, error string, arithmetic, counter update, old refusal or Result changes. The separate original-admission witness remains byte-exact to Source1. Existing tests and fixture/assertion literals are unchanged.

TEMPORARY-REMOVAL.json explicitly covers all three attributes and both witness blocks before strict/scoped/prepare/integrate. Removal must use those exact hunks over any subsequent repair, preserving the repair rather than transplanting an old full file. No permanent diagnostic API or allowance follows.

## Actual predecessor and future schema

Authenticated all78 members of runtime6 EXECUTION-MANIFESTd013cf5a798ed4aeab0142bdb5c0521f5d06d751954a2406e02ef05fa63627dd. Its actual `EXECUTION1/BODY-01.stderr` has exactly the two SPENT records209/192/1192/0 and209/163/1337/0, with no ADMIT record. The execution handover at7-17 records all6 child ENDs, five successful prerequisites and BODY101 with31/32 rows passing. Actual lower dependency debug_assertions=true and profile.test=false explain why cfg(test) would not observe this route. These records establish failed later debits, not each debit's owner or a justified repair.

Source2 REQUEST keeps maximum6, the same sole aggregate and body-only explicit environment, and updates only the SPENT schema with the numeric direct caller line plus fresh proposed runtime7 path. Actual compilation, positive catalogue, fifth-field output and source-site correlation remain unperformed. The line must be interpreted against this exact compiled afterimage, not a prior source offset. No old grant or artifact is reused as a new observation. No cause is inferred from the unchanged four-field tuples.

Only this review was written. No source/progress/helper changes, compiler, runtime, formatter, target or environment mutation occurred. Wider qualification, actual repair, temporary removal, strict/scoped/full working/LOCAL and final gates remain pending.

END
