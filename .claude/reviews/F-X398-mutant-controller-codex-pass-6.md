# F-X398, mutant controller, Codex pass 6

**Reviewed**: Successor6 against frozen successor5, two files, 90 added and 9 removed lines. Current controller has920lines and pure tests1311lines. Independent Codex reviewer `/root/f395_repair6` authored F-X395 only, no F-X398 controller, fixture, product or repair. Review wrote only this report.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Identity and evidence

Read input6 HANDOVER first, then governing instructions, canonical Q1104 contract, prior whole GLM pass5 and INT final7. Input6 manifest is c941a68c23b5752908221f45a27bb853db8e8dbd975ae8303e2c9a3d30dfb129 over16ordinarymembers. Current controller821898cb536dfec6efdddb310b1a6c84050346056777473d874f183a1b3fd75b and testsb43c5e2d131a415097474401672dc8ccf3ea75b8f4e037ce86d851323a15a891 match the authenticated packet. Deciding current code and raw/proof hashes were independently recomputed. Root-authenticated source13/config5, actual author END and unchanged predecessor evidence were consumed without product replay.

The retained actual RED uses the predecessor functional implementation with successor identity only and the same new tests. It exits1 with235assertions passed and2failed, specifically the public post-attempt status and actual attempt path. GREEN exits0 with28cases and237assertions passed, zero failures and empty stderr. These are consumed mock observations, not executions by this reviewer or native mutant credit.

## Q1104 closure

`controller.py:881` attaches the known actual attempt path to the original publication exception before re-raising that same exception. The real `main` reads that context at `controller.py:906`, emits FAILED_AFTER_ATTEMPT only when the known path exists in the exception context at `controller.py:908`, retains original kind/detail and returns1. Genuine early refusal has no invented attempt context and retains REFUSED_PRE_ATTEMPT. No source restoration, raw retention, publication retry, first-cause behavior or semantic kill rule was changed.

The fixture wrapper calls the real `main` at `pure_tests.py:249`, with the same executed controller namespace and actual `run_variant`, rather than replacing either function. `pure_tests.py:1198` injects persistent failure only at publication, after the ordinary eleven-child mock campaign. It verifies actual public status, original OSError/detail, exact retained attempt path, nonzero exit, both sets of eleven raw streams, no invented receipt/refusal and full GOOD restoration. `pure_tests.py:1231` independently drives actual manifest refusal before attempt creation and verifies its distinct status, original cause, zero children, no attempt path, retained refusal record and unchanged source. The actual RED fails the two intended assertions while the pre-attempt control passes. Q1104 is closed.

## Defects

None. 0 findings.

## Smells

None. 0 findings.

## Nitpicks

None. 0 findings.

## Not found

The implementation delta is confined to successor identity and propagation/classification of the known post-attempt publication failure. All26predecessor cases and their assertions remain in the test delta. Added entrypoint selection has the two concrete new consumers and leaves prior default behavior unchanged. No new framework, source swap, admission bypass, weakened assertion, receipt overwrite, artifact query, process discovery or automatic kill credit was introduced. Prior reviewed manifest/equation, env20, source13/config5 PRE/POST, exact-catalogue, bounded interruption, atomic restoration and exclusive-evidence mechanisms are unchanged and their accepted evidence remains applicable.

## Pending and scope

This pass executes no controller, fixture, Cargo or product workload. Read-only hash/diff/JSON utilities and the report-only prose/hash check are the only utilities used. Product source, HLD and external oracle evidence are unchanged and were not replayed. Seven actual GOOD native bodies remain accepted Root evidence. All seven mutants remain unapplied, uncompiled and unrun with zero kills. Root final acceptance, a concrete native grant, actual semantic qualification, scoped completion, integration and final sprint gates remain pending.

End of independent review pass. The report lease returns to INT, no confirmation pass requested.
