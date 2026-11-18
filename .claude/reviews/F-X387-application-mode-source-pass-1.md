# F-X387 application mode source pass 1

## Verdict and independence

1 defect. 0 smells. 0 nitpicks. The historical application writer does not establish its requested exact output mode independently of umask. Carrying it into the proposed umask077 application profile would create a mode mismatch for comparison.rs. This is a source-level counterexample, not an observed application failure.

I authored neither historical apply_same_tree/write_exclusive/check_source nor the new Base/application proposal. I read the lineage HANDOVER and map first, then the selected authenticated historical application source, catalog, protocol and relevant fixture/caller paths. Only read-only text/JSON/hash/stat inspection and this assigned report occurred. No candidate parser, compiler, import, function, application, process probe, source edit, new authority or cleanup occurred.

Let L denote `/private/tmp/s961-f387-restart68-lineage1`. Let C denote permanent checkpoint `S961-CODEX-RESTART-20261118-68` under the custody root identified by the sprint handover. S denotes C/payload/private-tmp/s961-f387-characterization-proposal6. These are historical source files, not recreated live Source2 or Target2 actors.

## Defect

### D1. Requested comparison mode is reduced by umask and never restored

S/apply_same_tree.py:251 creates the new exclusive file with the requested mode argument. The complete writer at :249 writes all bytes, fsyncs and closes, but contains no same-handle fchmod. Creation mode remains subject to the launching process's umask.

The actual historical source catalog records comparison.rs mode420, or0644, at S/SOURCE2-TREE-BEFORE/F387-SNAPSHOT-APPLICATION.json:1543. Application main passes that exact expected comparison mode into write_exclusive at S/apply_same_tree.py:362. Under the separately proposed Root launch umask077,0644 masked by077 yields0600. The writer would return successfully after writing correct bytes while failing its caller's exact-mode intent.

The staged verification at S/apply_same_tree.py:364 compares bytes only. It would not detect this mode reduction before replacing comparison.rs at :367. Replacement retains the new staged inode's0600permissions, rather than inheriting the former destination's0644mode. The updated source catalog at :359 changes only size/hash, leaving the original0644mode requirement intact. The post-replacement check_source at :371 therefore rejects the correctly written file at :230 with source drift. By that point the receipt has also been replaced at :370. No final success output at :373 would be reached in this counterexample.

Recommendation: in the reviewed successor, establish the requested mode using fchmod on the SAME actual returned write descriptor inside the existing guarded try/finally, before successful completion and fsync. Preserve the original first body error, saved traceback, actual same-handle close and fatal later/unknown-close policy. An fchmod failure is a body failure and must not bypass closure or become success. Do not loosen the exact source-mode check, change the source catalog to0600or weaken umask to hide the discrepancy. No API, quota, source role or resource-budget change is required.

The requested0600receipt and existing0600fixtures must remain0600. A blanket0644chmod would be wrong. Input fixture writer calls at S/input_binding_controls.py:283 and :286 intentionally request0600, and its executable-only fixtures request0700. Preserve each explicit requested mode. The main application's receipt writer at S/apply_same_tree.py:362 likewise explicitly requests0600.

This is one mode-preservation invariant. Root reserved Q277 for registration after this report. This reviewer allocates no new ID and performs no remediation.

## Authentication and full relevant path

L/HANDOVER.md is SHA-256 `865c03c157b08f2249092a8870c6b3906ca08f9172834641db7fff8e94a7ac9d`. L/LINEAGE-INPUT-CONTRACT.json is `408fcd2a6e5eebde164777630b167f6e824336f078b83dae07e0e7d85fa0b0ae`.

I authenticated the selected historical files against both the lineage map's exact pins and permanent manifestaa89127c6995de80ece9d9efdf22386088b5e25a58f7008e427e9e978e3ef40a. Actual archived bytes/fullmode/mtime, current copied ownership and single-link facts agree. Recorded historical device identity was not treated as a recreated live actor.

| Historical file under S | SHA-256 |
| --- | --- |
| apply_same_tree.py | `cca753a6d621301b74fbfa5f5871ccd813bdc6823af4f446efad45399882086e` |
| controller.py | `e77fb733d77967c6ffade6bef7c077f49f2d774c9090ab0befebe0d96e95bb54` |
| input_binding_controls.py | `676943d7dea15d2709a01e3c45df4f79e6ad1080264be303b4538180576b0c34` |
| PROTOCOL.md | `416b86b00bb0ce45add08cb73d4f3077dd710d78f10148404c9dc71f7686bf51` |
| SOURCE2-TREE-BEFORE/F387-SNAPSHOT-APPLICATION.json | `9cc6e263ea607031a50b8b5da2169261fc49f58b40654b6512c760edd6efd020` |

The complete relevant application path remains explicit. application_inputs at S/apply_same_tree.py:323 requires genuine application-only authority and exact packet/application source. Main at :333 then binds actual same tree/target identities, historical Source2 receipt and383selected rows, checks the pre-source and all beforeimage bytes, verifies whole forward/inverse source reconstruction, creates a new owned staging directory and prepares both complete staged files before replacement.

new_output at :147 refuses existing/aliased outputs and checks the parent. write_exclusive uses exclusive nofollow creation, no-progress refusal, fsync and a finally close. Its first body error/traceback is retained, and later close errors are attached before re-raising. Adding exact mode establishment belongs within that existing body/cleanup boundary, not in an unguarded step between open and try.

check_source at :217 traverses all expected regular source members and requires hash, size and stat.S_IMODE equality at :230. The application's byte-only stage check, os.replace sequence and final check provide a concrete reachable mismatch after all earlier valid inputs succeed. This is not a proposed relaxation of namespace, source identity, beforeimage, config, quota or error-priority policy.

The neighboring copy_archive function is a separate runtime archive path. It is not invoked by this application main and supplies no evidence that the application write established its mode. This pass does not qualify that separate runtime path or its future launch profile.

## Counterexample and execution limits

The umask077 application profile is a NEW PROPOSED Root launch condition. No actual Source7 caller, application command/grant or execution has been supplied here. I did not create a test file, call the writer, change umask or run an application to demonstrate the arithmetic. The finding follows from the complete source call chain and the exact recorded0644requirement.

The historical Source6 source also hardcodes the lost Source2 receipt and lineage at S/apply_same_tree.py:337. Its receipt's comparison hash958348b8differs from the current canonical23533230base identified in L/HANDOVER.md. A fresh Base cannot legitimately satisfy those old physical/receipt guards by changing names. Consequently this report does not claim that an actual fresh-tree run of unmodified Source6 reached the late mode guard. It identifies the mode defect that would survive carrying this writer into an otherwise valid new Base protocol under the declared restrictive launch profile.

The new Base capture/assembly/application protocol remains draft and unqualified. It needs independent complete source/contract review, genuine Root source/profile/IO/control/syntax/Base/application authority as applicable, actual current catalogs/identities and separate actual outcomes. The old383selected roster is not proof of a complete tracked repository, and no old receipt, grant, tool result, source identity or target cache is reusable as new authority.

No source application,0644to0600runtime failure, successful restoration, Native/Word/provider LOCAL, installed binding,49baseline, CI, SemVer or sprint acceptance is established. Required first/later error and unknown-owner protections remain obligations of the separate successor review and actual control campaign.

END. Assigned report only. Canonical writer lease returned after explicit untracked prose check and report hash.
