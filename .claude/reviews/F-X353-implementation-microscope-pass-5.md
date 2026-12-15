# F-X353, Corrective implementation microscope, pass 5

**Reviewed**. `work/f-x353-codex` at corrective base `db02ef3f8baf7a5d9a4592fb289264b9befaa758`, following original claim Base `005454edbb7736f4de8b506a887ed507563a099c`. Binary diff SHA-256 `1a959d0feecc92b58f6ec30ecb6c4a372fc8e36d6636b9dbfe367a3240bd6b7e`. Full-index binary diff SHA-256 `650d7688fd2ecb64ec654a73d04354b6285fac44b5456896b98cb96315edb877`. The corrective diff touches three existing files, with 358 insertions and 89 deletions. The two corrective obligations are recorded at `480d0b95e`.

**Verdict**. Zero defects, zero smells, zero nitpicks. Both corrective findings close. Pass 4's dispositions remain applicable to the unchanged areas.

## Findings

No defects, smells or nitpicks.

## Structural earning and active debit

At `crates/rdocx-oxml/src/text.rs:7070`, copy preparation validates disjoint actual coverage before active-part selection. A complete measured row can stage its exact-key grant and receipt when there is no active part or another part is active. Such a row has zero credit-eligible demand and leaves the actual demand in the ordinary portion. Only a covered demand segment belonging to the matching active original can convert the same Field's remaining balance into allowance. Clipped rows grant zero. A qualified immutable output carries its receipt through subsequent actual copies. A unique ownership move does not call the reservation path.

`crates/rdocx-oxml/src/text.rs:6115` pays ordinary demand before owner segments, checks output arithmetic and updates only the staged balances. `crates/rdocx-oxml/src/text.rs:7150` checks earned-plus-held arithmetic and reserves capacity before committing. A metadata fault clears staged grants and segments, and the existing ordinary reservation and its earlier errors retain priority. The original old-only successful branch drops uninstalled rows at `crates/rdocx-oxml/src/text.rs:7222`. Qualified completion rechecks budget under the same lock and installs only admitted rows into the reserved destination before return. The staged wrapper and W14 allocation paths complete their old Body writer before committing. A later Body failure drops the preparation gate without an earned grant. Actual current scalar spending remains under its own matching-active and exact-key check at `crates/rdocx-oxml/src/text.rs:6198`.

The focused test at `crates/rdocx-oxml/src/document.rs:53863` checks actual distinct copied storage and the exact 18,675-byte contribution, actual emitted work and zero credit debit for initial copies with enough ordinary work. It separately drains ordinary work and verifies no-active and wrong-active copy refusal with the original counters and balance, and later exact-key partial-copy debit only under the matching original. The detached old public route stopped at 153 later fresh copies after an initially inactive earn. The corrected public route completed the full 256, matching the initially active control. The corrected public probe also reaches same-key success after initially wrong-active earning and retains no-active and wrong-active later refusals after calibrated drain.

## Temporary note reader custody

`crates/rdocx-oxml/src/document.rs:15107` retains the previous installed producer generation only through a successful plain read of the same Source. The read still publishes its actual ordinary maps. Its returned Fields take the early return before any producer receipt issue. A fresh combined invocation starts without the old generation and installs a new generation only after producer metadata succeeds at `crates/rdocx-oxml/src/document.rs:15158`. A Pending result therefore leaves the actual returned ordinary model/read facts but gives no live generation to its partial receipts or the old model. Earlier parse and admission errors still occur before this change. The concrete offer at `crates/rdocx-oxml/src/text.rs:4788` requires the existing matching Source, operation, collector, generation and current occurrence. This does not widen ownership of equal or temporary models.

The in-tree case at `crates/rdocx-oxml/src/document.rs:53736` copies one real note, performs the intervening read, then copies and rewrites the second real note. It exercises both plain public entries and both stale and current offers after a genuine combined refresh. In the independent public pair the predecessor stopped after 297 fresh copies in each intervening plain-read leg and failed the 1,024-copy assertion. The fixed source completes 1,024 in both plain-read legs, keeps temporary and superseded offers at 297, and completes 1,024 after offering the actual current combined-read Field. The exact paired executable hashes are `86163b2b92d451be065ef530e65061194e642b6a39bd3b8c186587e0c39f25dd` for RED and `c90e52d19d9b9462d7a1ca97637f5fb8ee07ff7cd5095fdba34c70303f61c75e` for GREEN.

## Other lenses and evidence

- **Correctness, contract and panics.** Checked the actual transaction, bounded physical rows, checked allocation/overflow, Pending and sticky error ordering, active debit, and generation lifecycle. No additional fault found.
- **OOXML and structure.** Actual byte and map custody, markup, namespace meaning and reference recipe stay at the existing producer boundaries. No public API, second scanner, new quota, or stored copy was added. HLD04 reflects both adopted changes. No other HLD impact required by this corrective diff.
- **Tests.** Current scoped execution and detached baseline each report 23 passing tests. The three targeted mutants actually fail their selected assertions. Scoped strict Clippy passed. The external evidence links 53 signatures and retains the earlier exact live/stale/temporary distinctions and independent optional namespace allocation denial.
- **Hygiene.** The worker checkout has no untracked files or `samples/`, and `git diff --check` passed. Superseded probe artifacts were cleared before cutoff. The remaining pinned structural and paired witness binaries and their sources are active review evidence. The detached mutation controller cleans its temporary source/build tree. The two added controls perform no filesystem writes. The retained source and logs allow the active binaries to be removed after this review.

| Evidence | SHA-256 |
|---|---|
| `/private/tmp/f353-corrective-tests.log` | `120a1c617ad0fac14cb75a9e0aafa8e1d7ee743eb7f80f749960f230274c8fa2` |
| `/private/tmp/f353-corrective-lint.log` | `e370515d1a133de3314539194543ce63a8af2eac14452a8ddb6e05b7f069626b` |
| `/private/tmp/f353-corrective-external.log` | `92ec6be015ae42e279dc2a18f28fa099c9125a5dd664a67237feadca56e84615` |
| `/private/tmp/f353-corrective-mutation-summary.log` | `efe1951bd6a0f1765f5556524ebc48c404e3f1d9cab06bdf1ff09e8ec06cbfb3` |
| `/private/tmp/f353-structural-copy-scope.log` | `4f7b6e65d90cd195f8c0e871c74ee65d5e7e3e5999d3ab5b0c534aeb8d192cee` |
| `/private/tmp/f353-structural-copy-scope-fixed.log` | `44042dc40bb20bf8e5e11ac7107f8984c8b9bbcdaf57768bc936daa984df6ed8` |
| `/private/tmp/f353-temporary-note-reading-paired-red.log` | `c6873be230f0ee1fce24780a76f0fde8ee80f348dc21bc86e6d55d86aa8df454` |
| `/private/tmp/f353-temporary-note-reading-paired-green.log` | `1d3df9989a5967dc8784fba5886fb698c23b9a69361a0859b10c956c00963ece` |

I did not run Cargo or change source. The current receipts do not contain a new forced note-producer-metadata allocation failure following an earlier successful combined read. That exact Pending case was checked in source. The previously outstanding joined and broader provider acceptance matrices, successor integrated Native and hash runs, F-X333 production consumer routing, installed Python and final sprint verification remain separate.
