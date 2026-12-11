# F-X387 Root controller actual fixtures, pass 1

## Verdict and scope

Defects: 1. Smells: 0. Nitpicks: 0.

The actual journals qualify the finite bounded-pending and immediate-completed observations. The specifically authorized independent consumer could not recover the pending session through its tool context. Root subsequently recovered that same persisted session through the originating context and received terminal0. Both observations remain exact. Cross-agent recoverability is unqualified. No universal cause, host-wide session rule or controller runtime failure beyond these observations is inferred.

I authored neither source3 nor Root's fixture executions. I read the exact permissions, source3/source review, complete pending/completed journals and Root's subsequent saved origin recovery. Under the separate explicit recovery permission, I made one empty write_stdin observation against the persisted owned session. It threw Unknown process id. I did not retry, launch a process, signal, inspect a process, invoke the controller/candidate, access old B14 or change any actor/permission/status/shared record. Only this report was written. Root's later originating-owner observation was separately performed and saved by Root.

F denotes `/private/tmp/s961-f387-controller-fixtures1`. Source denotes `/private/tmp/s961-f387-root-controller-proposal3`.

## Defects

### D1, the independent-consumer recovery contract is not qualified by this host handoff

`/private/tmp/s961-f387-root-controller-proposal3/HANDOVER.md:9`

`/private/tmp/s961-f387-controller-fixtures1/ROOT-PENDING-RECOVERY-PERMISSION1.json:6`

`/private/tmp/s961-f387-controller-fixtures1/ROOT-PENDING-RECOVERY-PERMISSION1.json:12`

The fixture contract requires independent recovery of the pending actual session. The current recovery permission selects session21179 and this independent consumer. I read the exact saved identity from the pinned observation and submitted precisely the permitted empty wait. The actual tool call failed with Unknown process id21179 and returned no response object, session or terminal result. The explicitly granted independent-consumer route therefore does not meet the stated recovery requirement.

Root then used the identical saved session21179 from its originating context and obtained actual terminal0 with the expected finishing output, saved in F/ROOT-ORIGIN-RECOVERY1.json. This contrast is not proof that all cross-agent session access is universally unsupported, or that expiry, reaping or a particular host implementation caused the independent error. It does establish that this particular persisted-ID handoff did not recover in this consumer, while the originating owner subsequently did recover it. A bare saved session number plus consumer authorization is not sufficient qualification for the current cross-context recovery contract.

Keep the failed independent attempt and successful origin attempt separate. A separately reviewed operational contract can require originating-owner resumption and independent read-only assessment of complete saved API joins, with tool-context ownership explicit. Do not call that an independent tool resumption or erase the failed route. Root owns registration and disposition. No source patch, new fixture, retry or remediation belongs to this pass.

## Exact authorized independent recovery

F/ROOT-PENDING-RECOVERY-PERMISSION1.json is SHAa861ac9df653537f28774f7d151d3513736842cdfcf607f907ff2872a9716ae4. It permits one empty observation from this consumer, forbids launch/signals/candidate execution and pins the exact pending observation433c54103115b0693f1db1284a5d6ee8b49f18bc58fd35c224e9d9232764f559. The actual saved observation matches that hash. Its last_actual_tool_identity and WAIT-0001 response both carry actual session21179, matching launch and permission.

The complete actual inner request was:

```json
{
  "session_id": 21179,
  "chars": "",
  "yield_time_ms": 1000,
  "max_output_tokens": 1000
}
```

The actual functions.exec script was:

```javascript
const request = { session_id: 21179, chars: "", yield_time_ms: 1000, max_output_tokens: 1000 };
const response = await tools.write_stdin(request);
store("f387_controller_recovery1", { request, response });
text({ request, response });
```

The complete returned outer-tool outcome was:

```text
Script failed
Wall time: 0.0 seconds
Output:
Script error:
write_stdin failed: Unknown process id 21179
```

There is no write_stdin response object. The exception occurred before store/text. No chunk_id, exit_code, successful wait, new session identity or terminal fact is invented for this failed attempt. The exact request/error was immediately sent to Root for its separate durable record. No second independent tool call was made.

Root's subsequently saved complete originating-owner observation is:

```json
{
  "request": {
    "session_id": 21179,
    "chars": "",
    "yield_time_ms": 1000,
    "max_output_tokens": 1000
  },
  "response": {
    "chunk_id": "990385",
    "wall_time_seconds": 0.000004584,
    "exit_code": 0,
    "original_token_count": 9,
    "output": "ROOT_OWNED_PENDING_FIXTURE_FINISHED\n"
  }
}
```

F/ROOT-ORIGIN-RECOVERY1.json matches this whole mapping and SHA3662514e4a3355589ce75b16736f6d04b37aeeda6247b245fd77d7f269edde5b. This is Root's actual observation, not a successful execution by the independent consumer. It supplies the finite fixture's actual terminal result after the independent failure, without changing that failure.

## Source, permission and journal joins

The entire operative source remains4fd40b1861c25a6b120be8c3ce91588a59eb88d9f2c2ce11770bb2139ee4169b. The actual independent source report remainsc766ca47a3c6f09adb636978e8695495f5591239f3f08548c9a87d118cfc9807 with0D/0S/0N. Root's fixture permission pins both, limits execution to fresh owned Python print/bounded sleep fixtures and explicitly denies candidate/bootstrap execution, signaling and product/resource qualification. Its whole SHA isebb6049f199210bbeda52b585dd6e614284e258da61d7f901786b5dfb8c506fb. Root reported evaluation of the whole authenticated source in the actual functions host. This review did not repeat that evaluation.

PENDING1 permission/request is621 bytes, SHA6fc37ae2ee8876cc0d7879fcd784db5d22d0d60a85f9f3a85bf90606f88f46a0. LAUNCH.json is587 bytes, SHA5633f7a245aa5d72419070f33f5323fc13c6f4f0567ffaf29a3d9fcac11c938d. Its actual launch496ad5 returns session21179 and ROOT_OWNED_PENDING_FIXTURE_STARTED. WAIT-0001.json is305 bytes, SHA0ab3bc53bd16552900a058ba6eaaae2dad2d221cc620a9133ee02947a25a76c9. Its empty wait references exactly that session and returns nonterminal8725fe with the same session and empty output. Actual wall time is5.002380334 seconds despite the1000ms request, which is retained rather than treated as a guaranteed one-second deadline.

PENDING1/OBSERVATION.json is1351 bytes, SHA433c54103115b0693f1db1284a5d6ee8b49f18bc58fd35c224e9d9232764f559. Its entire launch/wait records equal their individual persisted files. last_actual_tool_identity equals the actual nonterminal wait response. max_waits1 was exhausted, and the result is PENDING_UNQUALIFIED with advance_authorized/resource_release_qualified/semantic_green all false. No second controller wait or next case is claimed from that observation. The later independently authorized and origin-owner recovery attempts remain separate decisions.

COMPLETED1 permission/request is516 bytes, SHAc98db4a81d405ebb7ebbf11d3edf68c5071db4de4f2e02eb2214ba8e6c81b006. LAUNCH.json is469 bytes, SHA594cd5b684a5198511d71b0e6e26b1e0aab73d330038747206d7a4ed096e61ff. It records actual immediate c75e46, terminal exit0, no session and exactly ROOT_OWNED_COMPLETED_FIXTURE plus newline. OBSERVATION.json is895 bytes, SHA23bfc4415c4da89546e2cc08ccdc935812c1ccedc55802d033a4853b62983151. Its one complete record and last identity equal that launch. Status is ACTUAL_TERMINAL_UNASSESSED and all three authority/qualification flags remain false. There is no fabricated wait for this already terminal fixture.

Every journal launch request equals its own permission/request mapping. Both journal directories are mode0700 and all seven permission/launch/wait/observation files are regular mode0600. Current whole-file hashes and joins were checked directly. Source3's successful journal path includes file, journal-directory and new-directory-parent fsync steps. The present normal-run files and Root's reported returned operations establish finite journaling observations, not an independent syscall trace or a crash/power-loss experiment. No successful normal fixture proves universal persistence or survival of temporary-file deletion.

## Zero categories and qualification limits

Smells: 0. Nitpicks: 0. No additional current file-join, completed-output, pending-bound, invented-terminal or automatic-advance defect was found. The actual failed independent recovery is the single contract finding. Journal-failure, API-error and crash paths were not exercised as additional fixtures in this pass.

The finite actual completed and originating-owner-recovered fixture outcomes do not establish resource cleanup/release, signal policy, process-global identity, all-host or all-agent API behavior. Independent cross-context recoverability remains unqualified. Candidate actor/control/bootstrap/grammar execution is absent. Native21 B14 launch identity remains UNRECOVERED and its terminal UNOBSERVED. No new fixture result reconstructs those missing historical API facts.

All existing bootstrap/control coverage and Base/application/readiness/access, native/OS/C2/provider/product/Word/CI/SemVer/final gates remain unqualified. No Root adoption, new source/spec/actor authority, status change, approval or whole-product acceptance follows this report.

END with1 defect,0 smells,0 nitpicks. Return the sole review writer lease to Root. No remediation or confirmation pass follows.
