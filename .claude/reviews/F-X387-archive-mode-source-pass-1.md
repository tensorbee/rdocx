# F-X387 archive mode source pass 1

## Verdict and independence

1 defect. 0 smells. 0 nitpicks. The archive-output writer has the same requested-versus-actual-mode invariant failure as Q277's application writer. This report supports extending that existing invariant to its other concrete consumer. It does not allocate a duplicate finding ID or claim an actual archive failure.

I authored neither the historical archive/application/controller/fixture writers nor the proposed new runtime/caller. I read the lineage HANDOVER and map first, then the complete mode-sensitive writer bodies, callers and guards in the selected three historical programs. Only read-only source/JSON/hash/stat inspection and this assigned report occurred. No candidate parser, compiler, import, function, fixture, application, runtime, grant, source repair or cleanup occurred.

Let L denote `/private/tmp/s961-f387-restart68-lineage1`. C denotes permanent checkpoint `S961-CODEX-RESTART-20261118-68` under the custody root identified by the sprint handover. S denotes C/payload/private-tmp/s961-f387-characterization-proposal6. S is documentary archive source, not a recreated live source/target.

## Defect

### D1. Archive output loses source mode under the proposed restrictive umask

S/apply_same_tree.py:284 opens the exclusive nofollow archive output with stat.S_IMODE(before.st_mode). The complete copy_archive body contains no fchmod. Its source can be a real0755executable because :275 requires a regular file with an execute bit rather than owner-only mode.

Under the proposed future Root runtime/caller umask077, requesting0755creates0700. The archive may receive every correct byte and fsync successfully, but the exact mode comparison at S/apply_same_tree.py:306 then rejects0700versus0755with separate archive inode/mode correspondence. The subsequent exception handler at :309 retains that first body error, and the finally block closes actual output then input handles. No successful archive result is returned.

This consumer is concretely reachable from S/controller.py:439. After a genuine successful build and exact Cargo artifact selection at :432, the inner controller requires the artifact under its target, selects RUN/archived-rdocx-libtest and calls the cached application's actual copy_archive. At :440 it independently checks original/archive digest equality. The archive is then used for exact list and run at :442 and :446. The mode rejection occurs before those later selector/probe phases, so it could block a valid runtime even with a correct executable and bytes.

Recommendation: establish the explicitly requested source mode with fchmod on the SAME actual output_fd, inside the existing guarded body immediately after successful output open and before copy writes/fsync. Preserve original source-path/descriptor checks, byte/digest/size checks, exact output mode/inode/link checks, first body object/traceback, fsync, actual same-handle output/input cleanup and fatal later/unknown-error policy. An fchmod failure must remain a body failure and must not skip closure or permit archive success. Do not weaken the mode guard or alter umask as a substitute.

Preserve each caller's explicit mode. Do not force every publisher to0755or0644. The correct policy includes0600private receipts,0644source where requested,0755real archive when that is the actual source mode, and0700owner-only executable fixtures. This is an extension of Q277's single exact-mode invariant, not evidence that the intentionally private fixtures should become more permissive. Root owns registration/disposition of that extension.

## Complete selected publisher inventory

I inspected every direct output-creating os.open in the three selected programs and their concrete callers. Read-only descriptor opens are not publishers.

| Publisher and concrete callers | Explicit mode intent | Consequence under proposed077 |
| --- | --- | --- |
| S/apply_same_tree.py:249 write_exclusive, application stage call at :362 | Catalog comparison mode0644and private application receipt0600 | Previously reviewed Q277:0644becomes0600without fchmod, while0600remains0600 |
| S/apply_same_tree.py:273 copy_archive, controller call at S/controller.py:439 | Actual source executable mode, including0755 |0755becomes0700and the exact correspondence guard rejects |
| S/controller.py:237 record, callers at :388, :409, :421, :441, :449, :450, :463 and :472 | Fixed0600request/receipt/environment/artifact/custody/summary records |0600remains0600under077, with no reason to broaden private records |
| S/input_binding_controls.py:256 write_exclusive | Fixture-specific0600or0700 | Both remain exact under077, and callers retain their original private/owner-only intent |

The input-control callers include packet/manifests at :283 and :286, atomic/private replacement at :312, cloned fixture inputs at :323 and :326, fake tools at :333 and :364, grants at :344 and :380, source/control receipts at :358 and :361, config fixture at :385, archive executable fixture at :399, raw runtime fixture at :407 and FD/control/summary records at :516, :537 and :538. None requests0755or0644in this historical fixture path. The0700archive fixture does not expose the real0755archive counterexample.

All four publisher bodies use exclusive nofollow output creation, progress-checked writes, fsync and finally close with first-error preservation. The archive copier additionally has two actual descriptor lifetimes and must preserve their cleanup order. The appropriate correction establishes requested modes within those existing boundaries, without removing source/FD/error checks or changing quota/API semantics.

Owned output/staging/control directories request0700. They remain0700under077. The controller delegates subprocess logs/leases to compatibility_process at S/controller.py:391. Those are separately owned provider outputs, not direct descriptors created by these four writers. This finite inventory does not claim a complete provider/world publisher audit or qualify that provider's modes/resource policy.

## Authentication and scope separation

The complete selected application/controller/input-control source bytes match both L/LINEAGE-INPUT-CONTRACT.json pins and permanent manifestaa89127c6995de80ece9d9efdf22386088b5e25a58f7008e427e9e978e3ef40a. Actual archived fullmode/mtime, copied ownership, sizes and single links agree.

| Historical source | SHA-256 |
| --- | --- |
| apply_same_tree.py | `cca753a6d621301b74fbfa5f5871ccd813bdc6823af4f446efad45399882086e` |
| controller.py | `e77fb733d77967c6ffade6bef7c077f49f2d774c9090ab0befebe0d96e95bb54` |
| input_binding_controls.py | `676943d7dea15d2709a01e3c45df4f79e6ad1080264be303b4538180576b0c34` |

The earlier application-mode report7effceea0861f44c8e8d96c472898ad58ee1549cf764e88217658d71b2d44057 explicitly excluded the archive runtime profile/path. This separate audit supplies that conditional caller and guard analysis. It does not amend the earlier report or pretend the second consumer was previously qualified.

The new Root runtime/caller umask077 is PROPOSED. No actual Source7 runtime/caller, grant or execution exists in this evidence. I did not create files, run an artifact, call copy_archive or change umask. The0755to0700counterexample follows from source plus the declared proposed profile. Historical launches with other masks may behave differently, and no historical Source6 failure is asserted here.

Successful build, valid current artifact, all preceding source/grant/resource guards and a real0755input are conditions of the late archive counterexample. The old Source6 hardcoded lost physical lineage is not made valid by this report. Fresh Base/protocol/source/admission/control/application/runtime authority and actual outcomes remain separate missing gates. A first archive mode failure would not qualify later list/run/34-row observation or resource completion.

No new API/quota, product fix, source application, archive execution result, healthy restoration, provider LOCAL, NativeAll, Word, installed binding,49baseline, hosted CI, SemVer or sprint acceptance follows. Root may adopt this as the additional Q277 consumer and enter normal remediation after this review ends.

END. Assigned report only. Canonical writer lease returned after explicit untracked prose check and report hash.
