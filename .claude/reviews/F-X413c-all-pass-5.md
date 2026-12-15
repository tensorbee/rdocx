# F-X413c first-page paragraph spacing, pass 5

Reviewed the staged two-file diff at 8ff3144ed, with 11 additions and 6 deletions. Its binary SHA-256 is 63d84dfe33a04b0f3f52f0370c5efe74047e15ceec9b2f1da08b05ca6721662d. Test line numbers refer to that staged source.

**Verdict** 0 defects, 0 smells, 0 nitpicks.

The original eighty-paragraph input still sets the first paragraph to 6 pt before and the rest to 6 pt at `crates/rdocx/tests/regression_test.rs:46688`. The same fixture varies just the first spacing in its independent zero-opening control at `crates/rdocx/tests/regression_test.rs:46709`. The deterministic layout measures actual physical pages. With 14 pt lines and 7 pt collapsed gaps, 31 lines take 644 pt, leaving 4 pt before the page boundary. The first 6 pt therefore moves one line to page two. Page two suppresses the opening space after a soft break. The existing pager implements that distinction at `crates/rdocx-layout/src/paginator.rs:2485`, `crates/rdocx-layout/src/paginator.rs:2645` and `crates/rdocx-layout/src/paginator.rs:2673`. The HLD example at `docs/hld/08-rendering-spec.md:3669` matches these values. The five-paragraph gap and compatibility-mode gates continue to exercise separate behaviors at `crates/rdocx/tests/regression_test.rs:46705` and `crates/rdocx/tests/regression_test.rs:46717`.

The old six-point case failed with physical page counts 30, 31 and 19. The current regression source linked against the pinned canonical libraries passed the two opening-space cases, the compatibility assertions, cell spacing and the table boundary. Correctness, contract, panics, OOXML, tests, structure and hygiene have no findings. The new control uses an in-memory document and the existing deterministic layout measurement.
