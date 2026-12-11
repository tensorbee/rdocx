# F-X358, Source20 scoped borrow order, pass 19

**Reviewed**: One existing production drop-order change in document.rs, one line added and one removed. Independent reviewer /root/f358_native18_review is different from author Retire.

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

Read HANDOVER first, the Q2029 correction and preserved Q2030 classification erratum. Confirmed worker work/f-x358-codex at11b52ba62cc2a321667e669f3afc8729e813ef3a, both in-progress rows and unchanged canonical1559449Bad7ec275. Authenticated all19 packet members under00e04a3551d7827e4a00d1573cbcab3973583e76d68f2c230532cd56238f850d, current355 sources, config29 and HLD5. Current document5656016B57d1c0cd matches AFTER. Only document.rs differs in the7807 tracked inventories.

At document.rs56476, related sources borrow from read.owner(). Canonical selection also depends on that held read and its related sources. At document.rs56632 the corrected order is drop(canonical), drop(related), drop(read), then the existing debug read-phase drop. The unchanged candidate mutation follows at56637. Dependent source Cows therefore end before their owner can be moved, with no clone, widened lifetime, currentness waiver or different mutation boundary.

Independently verified the exact one-anchor forward and inverse transformations over the whole file. BEFORE equals the Source19 AFTER image. Every other production byte, fixture, assertion, carrier behavior and source-policy check remains unchanged. No formatter was needed or run by this reviewer.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Limits and return

Actual62335/30d9fb was a production E0505 compiler stop, as corrected by the preserved erratum. No catalogue or body ran. This static correction supplies no new compilation, mutation kill, Native PASS, LOCAL or whole-feature acceptance. All twelve still-unvisited selected bodies and broader recorded gates remain due.

Only this report was written. No source, progress, formatter, compiler, runtime or target change occurred. Review END.
