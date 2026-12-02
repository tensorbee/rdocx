# F-X358, Source11 and Source12 affected repair, pass11

**Reviewed**: Source11 two-file production repair and Source12 one-line test operand migration. Root reviewer differs from Retire author. Read both HANDOVER files, semantic and format deltas, actual before/after/inverse and original Source10 whole assessment and diagnostics.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in this bounded repair. Layout runtime remains unqualified.

## Evidence and assessment

Authenticated Source11 all34 members under manifest053a44e40d86ddbb805a27fc70e4e8e962069c76f6fca0d41a12b917eab9b359 and Source12 all17 under5419c95cb9a222ec82318bba61a59bc37f3d9e8113e667ccb7493e1fb109fb37. Source12 current progress40679B1ffd4545 and all recorded7807/355/index/filesystem/config29/HLD5/canonical17cc preservation retain the same six-file Source10 cohort outside the exact repairs. Source11 tests were unchanged, then Source12 changed only the one obsolete call operand.

At `crates/rdocx-layout/src/engine.rs:5560`, header/footer helpers no longer receive both mutable Engine and a separate borrow of its completion field. Their actual uncached measurement paths instead borrow the same Engine painting manager and completion context as disjoint fields. Context ownership, lazy creation, operation resets, cached/uncached return/error behavior and public signatures remain unchanged. No take/replace, clone, replacement manager or TLS is introduced.

The spacing-only helper at `crates/rdocx-layout/src/engine.rs:17181` and its call lose only the unused context operand. The spacing/border algorithm is exact. The table retained-context collector at `crates/rdocx-layout/src/table.rs:2034` now fixes its existing OxmlError result type, without changing checked output growth, the shared visitor or the old infallible collector's continuation skip.

Source11's actual later CHECK found one old test still passing the removed ninth operand. Source12 removes only that temporary from the header/footer test formerly at engine.rs29296. The actual Engine already owns the operation context, and fixtures, expected values, assertions and production remain unchanged. This completes private caller migration while preserving the normative one-manager operation. It composes with the prior Source10 full assessment, without rewriting either failed compiler epoch as passed.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Remaining qualification

Actual successor four-crate CHECK and the five new Layout families plus affected existing geometry/transport controls remain required. Public method/export callability, all eleven-callable HLD/client/SemVer obligations, Native current-owner/default completion/publication/lifecycle/REF/evaluator and whole LOCAL/final gates remain pending. Only this report was written during review. Review END.
