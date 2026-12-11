# F-X387 Mixed owner operands, material pass 1

Independent reviewer: Root. Author: f407_changed_contract3. Audit only, no source or scratch changes and no build or runtime.

## Custody

Authenticated all21 members of Source27 manifest30604d877bcd9f0183238b0eff550e117297bf95c2b69faef41005cc3f2c7e51, and current comparison5557207bb8c89ec8380adb87bf436daf2cc904228d16ad0820fa27eb0cf2dadd and progress5b0c02a10743f2c1bde2d776cccd5f38ffea982dac188c3aaad29cbd101d3dca. The predecessor is Source26 actualRUN72139, with its directfalse/representations1/cells1 outcome preserved.

## Defects

None found.

## Smells

None found.

## Nitpicks

None found.

## Assessment

Citations bind comparison.AFTER.rs in `.claude/scratch/F-X387-Mixed-owner-operands-source27-20261130/`. Lines9702 through9719 evaluate the original owner-path, slot and part-span comparisons once each in the original short-circuit order. Each local bool returns unchanged. The cfgtest three-byte state observes only an already evaluated comparison, retaining zero for unvisited later operands. The existing exact_field result, following domain guard and direct accumulation are unchanged.

Lines9721 through9728 print only the three outcome codes with the existing probe sequence and call. No owner values, extra comparisons, input reads, index walks, parser calls or Source operations are added. In ordinary compilation the pure local bool wrappers remain, as explicitly disclosed, with identical borrow/equality and short-circuit behavior. The inverse restores the exact original expression before strict gates. Entire tests,105 work fields and initializer remain unchanged.

Verdict: 0 defects, 0 smells, 0 nitpicks. This observation does not establish a repair or qualify product resource use. Source27 remains uncompiled and unrun. A separate focused request and Root native grant are required. Prior ten applicable functional passes retain their source limits and are not reruns.
