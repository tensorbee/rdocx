# F-X375 Code4 controls8 source pass7

## Verdict and scope

2 defects, Q-S961-INT-257 and Q-S961-INT-258. 0 smells. 0 nitpicks. Q255's current control/source root exclusion is source-closed, but the new legitimate receipt positive bypasses tracked closure and does not discriminate actual redirection. All controls, units, mutant replays and P1 remain UNEXECUTED. Source11 finite proof and compatible v2seed remain MISSING. No Root loader, grant, negative proof, admission or product/build authority follows.

Read /private/tmp/s961-f375-code4-admission-controls-proposal8/HANDOVER.md first, SHA-2566c4d96bbd40f71260f58be57dc51915ab808cf61e611e1d545869aab9baf4575. Read the completed predecessor reviewcc3c3f9b, actual current programs, three component schedules, alias inventory, current/prior contracts, source/recipe changes and complete custody/inverses. No candidate parsing, AST, import, function, unit, control, mutant, OS/process probe, Cargo, Native operation or grant occurred. Only read-only source/text/JSON/hash/stat/literal-hunk correspondence and this exclusively leased report were performed.

## D1, Q-S961-INT-257: direct close bypasses the tracked stream protocol

At /private/tmp/s961-f375-code4-admission-controls-proposal8/controls.py:589, the receipt-member positive obtains the actual TrackedStream returned by adapter.io_open. At :593 it calls stream.close directly. TrackedStream has no close method. Its __getattr__ at /private/tmp/s961-f375-code4-admission-controls-proposal8/context_adapter.py:550 through551 delegates that call to the underlying real stream.

The actual owner bookkeeping is performed only by TrackedStream.__exit__ at context_adapter.py:553 through559. That path marks the same ticket closed, removes its active descriptor and records the real same-stream close return. The positive uses only with adapter, not the tracked stream's context manager, so direct close never performs that protocol.

Even when the real underlying close succeeds, ticket.closed remains false, its active entry remains and no close disposition is recorded. qualification at context_adapter.py:520 through532 therefore retains the ticket. It may also record EBADF from the already closed descriptor, which controls.py:599 through600 makes fatal. Even without that error, the mandatory tracking_empty/no-remaining/real-close assertions at controls.py:605 through607 cannot pass. This is a clean-execution source counterexample, not an observed control run or actual FD leak claim.

INT adopted recommendation: use the actual existing tracked context-manager closure, preserving original read E and later close/restore/qualification errors under the shared owner. Do not manually clear active/tickets or set a fake closed flag. If a different close interface is genuinely necessary, it requires a substantive reviewed lifecycle implementation, not a forwarding or fabricated receipt. Actual successful closure and error companions remain future evidence.

## D2, Q-S961-INT-258: equal bytes do not discriminate actual redirection

At /private/tmp/s961-f375-code4-admission-controls-proposal8/controls.py:567, the owned replacement contains exactly the original member's bytes. The later positive at :605 through607 checks observed==original, one opened record, any real close, restoration and an empty roster. It never joins the actual opened ticket/event to nominal and replacement paths or verifies the opened descriptor's physical identity against the owned replacement.

Thus its claimed actual redirected-read witness lacks a discriminator against a mapping implementation returning nominal instead of replacement: the read sees identical bytes, one stream and the same close/count shape. Once D1's closure is corrected, that wrong nonredirecting implementation can satisfy these assertions. The source currently records actual paths in FileAliases.io_open at context_adapter.py:464 through471, but merely persisting an unchecked record is not the required assertion. D2 is distinct from the lifecycle failure in D1 and does not claim the frozen code actually performed a wrong read.

INT adopted recommendation: assert the exact actual ticket/open nominal-to-replacement correspondence and the real opened FD's device/inode identity against the owned replacement before close. Add a genuine bypass/no-redirection negative or separately pinned physical mutant that those same assertions detect. Preserve meaningful real original/full-row/member and owned-replacement prerequisites, complete same-FD closure and earliest/later fatal error custody. Equal bytes, labels, planned mapping or counts alone cannot establish actual redirection. No fake Root seal or earlier input failure earns this component frontier.

## Independently authenticated custody

Bounded streaming metadata utility session13879 completed with actual final receipt0df6f9exit0. It authenticated all19,066payloads,1,054,725,623bytes and complete physical membership under manifestbfaea82235b06af6bbd5021e6c75a66f9684088b51fd97482b94de8061969c7b. Hashes, sizes, full lstat modes, mtimes, regular-file status and single links match.

All19,017named beforeobjects comprise15,979controls7 files and3,038Source11 files. Actual original/retained bytes, modes and mtimes match, with distinct inodes and single links. Physical block sharing was not measured. All nine complete literal forward/inverse pairs reconstruct exactly through a bounded hunk checker, without whole-file quadratic difflib. Seven Source3peers remain byte-exact. All274old recipes and overrides are exact. Three additions produce277unique authored keys.

The current source remains independently reviewed Source11controller69abdf57ba1e316507ce2de78c7cd3d9d131e3e6fa49ac5f1677e530e3a22e08 and report85b6912a. Current controls.py is30de88e72fc7efeb14f8add761cf7145973f15cc51f8d5dc648809b26ee47500. Adapter is1aafe4a310196a8c5b86b57b509d031f25bddf6cdc85289e4120479e12a909c7. Physical mutant bytes and inherited source/Root/runtime records were not changed.

## Q255 repair and component scope

The adapter owns one actual CONTROL_ROOT/CANDIDATE_ROOT pair and checks its exact own file location. The driver imports that same pair, derives SOURCE from it and requires its actual packet root to agree. An unretargeted future copy fails before alias use. FileAliases now excludes the current pair plus finite historical controls1through7/schema1through10names. Historical roots are categorical protected names, not operative reads. See context_adapter.py:16 through27, :402 and controls.py:12 through24.

The current-control/current-source negatives physically read their exact admitted CASES/candidate manifest and a real bounded owned replacement before invoking the actual component with explicitly UNTRUSTED finite mapping/input rows. They require the exact categorical constructor message/frame and no installed IO aliases. Missing input, fake Root context or unrelated earlier rejection cannot qualify them. These two refusal paths have no additional source findings. The legitimate positive's distinct gaps are D1 and D2. None of the three component fixtures authorizes production source aliases or invokes a candidate/full wrapper. See controls.py:555 through584 and :823.

All inherited normal/meta/full alias consumers retain exact receipt/member allowlists and proof protection under the common repaired guard. Named-helper and quiet copied-reference units remain no-alias scopes. No new Root-proof rewrite, directory/cwd alias or source/global/closure replacement is permitted by the current-root fix.

## Preserved contracts and pending authority

Ten named semantic variants, four separate physical mutant replay routes, all12Q248requirements/33quiet schedules, exact original dispatch index37 and Q245full-row/member binding remain. Q231 whole-case first-error ownership and Q246real IO custody remain unchanged outside the new positive caller's D1misuse. Original264recipes retained by controls7 remain within the exact274predecessor set.

Current authored counts are277keys,275required and two historical ineligible keys. The impossible genuine55624deep case remains historical BLOCKED/inapplicable, never passed. The distinct earlier history refusal is not deep or semantic-helper credit. No actual Q255closure or Q252final closure is inferred from counts or source changes.

Proposed data5v3 remains refused by the v2reader. Genuine compatible v2seed, current Source11 finite Root proof, broader174/source/resource/capture/final/outcome declarations, runtime-review anchor, actual loader/eligibility/grant, negative proof, mutant results and P1 remain absent or unperformed. Current proof3 is historical Source10metadata only. Final product/provider/installed/Word/hash49/resources/CI/SemVer/sprint gates remain due.

## Independence and handback

The reviewer did not author controls5through8 or Source11. The reviewer authored historical controls4, Source8schema and data5. Those artifacts are not independently reapproved or admitted here. Retain actual independent controls4baseeb9dd678, Source8base5bc33fdb, Source9e58d8547, context4a9ea7ef5, context5data83e44fb0, Source10a916965a, Source1185b6912a and controls5/6/7reports90439f54/fde419c0/cc3c3f9b with their own original scopes and author limits.

Review ENDED with2D Q257/Q258,0S0N. Return the sole report lease. No confirmation review, source remediation or execution follows inside this audit.
