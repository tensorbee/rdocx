# F-X352 debug reopen comparator frontier contract pass 1

Independent assessment of Root's new policy proposal. I authored the predecessor preparation/reopen STOP and adjacent outer/bridge contracts, not this alternative. Those artifacts are comparison context, not independently certified here.

Read HND first, complete CONTRACT/PINS/MANIFEST and the exact actual comparator/reference bodies. Authenticated all three members and four direct pins. CONTRACT is ce83d98b451bd9c6e373f7360bec45012ea32439a77a0a7aa270901cbf78ade3. No predecessor membership recursion or execution was used.

## Findings

Defects: 0.

Smells: 0.

Nitpicks: 0.

## Assessment

This is an explicit new comparison frontier, not a claim that cumulative-budget asymmetry disappeared. Actual document.rs:31301 still creates its debug copy, runs primary reopening, then attempts reference ZIP reopening before invoking the comparator. CONTRACT.md retains that order and does not skip the reference through an early pending-state test. The two owned results remain distinct observations. No copied/reset ledger or derived root is proposed.

The proposed helper's Result<()> has exactly two new-only Err producers. All old assertions remain panics, and reference/saved serialization Err values remain comparison inputs. That bounded channel justifies the caller's new_failure name without message, io::ErrorKind or arbitrary-result classification. Conversion to the existing Native error still needs source/type proof as acknowledged. No producer cause is reconstructed from a refused flag.

Result::and has the required ownership/type direction: with an actual primary Err it returns that original error, while with primary Ok it drops that candidate and returns the helper's actual new Err. The caller supplies the public function's result type for the second Result. No primary Error clone, fake successful model, catch or cached diagnostic is needed. This rule is specifically for the helper's new-only Err channel. Healthy old assertion panic paths still retain their existing priority, so this is not a universal promise that every primary Err returns past a reached debug panic.

The first query occurs after both reopen attempts and before match-arm assertions/saved work. A pending refusal or poison can therefore preempt those UNREACHED comparisons, even when a reference-only old error would otherwise cause an oracle panic. The proposal discloses that loss of reachability directly. It does not relabel the reference error or declare it a Resource. Actual primary Err remains preserved when that new query returns Err. An implementation requiring unconditional old comparison semantics would still retain the predecessor STOP.

After a healthy first query, the actual document.rs:9261 branch order is preserved: model, identifier and package checks before saved work in Ok/Ok, error-string equality in Err/Err, original mixed-result panic otherwise. A reached mismatch is never caught. Targeted ordinary payload-equality inspection supports retaining the actual comparisons rather than serializing again to invent comparison data. This review does not claim those operations are cost-free.

Both saved-copy attempts remain real when their branch is reached. The left result and its old String mapping precede the right, which still executes even if the left is Err or records refusal. The same mutable parent is reborrowed sequentially and both reborrows end before the second query. Existing cold-copy/reset, inherited byte work and observation suppression stay intact. Result Vecs/error Strings remain owned until the final comparison or actual new failing frontier. No saved Err escapes through the helper's new-only channel.

The second query is after both saved attempts/mappings and before their final assert_eq. Thus it cannot erase already reached model/identifier/package panics or skip the right saved attempt merely because the left failed. On query failure the helper returns an actual Err, never Ok for a skipped assertion. On healthy status the old saved-result comparison still runs. No third immediate check, new allowance, root or output exemption is added. True outer mutation/delivery finalization remains separate.

The policy honestly permits new refusal to preempt later oracle work/assertions at two specified points. It does not preserve all historical debug diagnostics under refusal and does not claim otherwise. Existing exclusive-call/no-escaping-owner conditions, real parented serializers, lower query provider and genuine witnesses remain necessary. No fake operation or independent root can make this source-ready. Root selection of the new behavior remains required after this clean contract assessment.

## Limits

No source implementation, compiler/runtime result, typed lower provider, complete forest, Source/Original authority or formal advancement follows. The contract explicitly retains those gates. Only this review file was written. No source/shared/live/target, Cargo, process, held-tree or unrelated optional implementation work occurred. Review pass ends here.
