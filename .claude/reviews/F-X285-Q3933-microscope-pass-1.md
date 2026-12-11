# F-X285, Q3933 direct paragraph location, microscope pass 1

**Reviewed**: Working diff over `d472e971aa8265015e59af063dd032038ecc349f`. Three files, 126 additions and eight deletions. The changed Native file SHA-256 is `a4e0459f0fc64aa9363c0f9bdee3f5f578b03ab607e7a2955b43e11f87eef16e`, matching the targeted GREEN request.

**Verdict**: 2 defects, 0 smells, 1 nitpick

## Defects

### D1, Resource validation moved after writer-proof work

`crates/rdocx/src/document.rs:47134`, `crates/rdocx/src/document.rs:47149`, `crates/rdocx/src/document.rs:34663`, `.claude/plans/F-X285-design.md:252`

On the admitted direct route the new code takes the writer mutex, evaluates the current writer proof, and computes the exact span comparison before running the second resource check. The original second writer checks resources before acquiring the mutex or evaluating that proof. The approved amendment places original resource validation before reuse admission. The first writer has already validated the same immutable typed body, which explains why the currently observed successful and related-story refusal cases agree. This is a contract-order discrepancy and the reviewed source provides no example of a changed public error. Retain the original validation order or narrow the approved contract with an explicit immutable-model proof for this reordering. Preserve the fallback's real validation and writer evidence.

### D2, The qualifying work assertion accepts a replacement full assembly

`crates/rdocx/src/document.rs:85148`, `crates/rdocx/src/document.rs:85163`, `crates/rdocx/src/document.rs:85177`, `.claude/plans/F-X285-design.md:258`

The target sample records independently counted normalized copies and full assemblies. The test checks zero assemblies in the preliminary eligibility sample and checks the exact assembly count in the proof-disabled sample. The positive target sample asserts only its copy count and therefore passes with one copy plus one assembly. That would preserve two actual materializations and defeat the accepted mechanism. Require zero assembled outputs in the positive target window at both sizes while keeping the actual two-copy predecessor RED and separate proof-disabled two-assembly control.

## Smells

Zero.

## Nitpicks

- `docs/hld/12-testing-strategy.md:5310`, the local fixture has 25 or 100 generated rich paragraphs plus two plain body paragraphs and a table. Describe the sizes as generated rich-paragraph counts with additional slot-discrimination items. The original 25/100 performance workload remains separately specified at `.claude/plans/F-X285-design.md:263`.

## Reviewed with no additional findings

- **Occurrence and error order.** The facade slot and controlled ordinal are selected before any source work. The direct branch moves the always-owned first source XML into a local vector, reborrows that exact vector into the same complete source list, and uses the same initial owners-only layout attempt and fallback. Related-source reads and owners finish before body selection. The controlled branch still uses the original story-source and owner path. The direct locator preserves the paragraph-kind filter and physical slot. The old missing-body and absent-index branches remain reachable at the same points. See `crates/rdocx/src/document.rs:37035`, `:37155`, `:47106`, `:47114` and `:47157`.
- **Lifetime, lock, and fallback.** Consuming the source vector ends the XML reborrow and all related-source borrows before the direct finder. The scoped writer lock returns only a Boolean, dropping before either locator call. The finder can acquire the same mutex through `main_story_layout`. Current kept opening bytes, canonical-record eligibility, complete writer proof and exact ranges are checked together. A declined proof still uses the original second writer and its cache updates. No owner reset, copied model, persistent cache or changed OOXML emitter enters the admitted path. See `crates/rdocx/src/document.rs:34676`, `:37428`, `:39499`, `:47120` and `:47134`.
- **Consumers.** Native custom marks still resolve the staged note-edited paragraph before acting on its real run. Chart legend still requires a direct facade target and independently validates chart owner and relationship. PyO3 Body paragraph replacement still validates and borrows its live handle before Native location and existing scoped publication. The binding's `ParagraphLocation::native` and body run-position snapshot retain their distinct checked error/absence translations. No Native public signature, PyO3 export, stub or package layout changed. See `crates/rdocx/src/document.rs:44854`, `:47576`, `crates/rdocx-py/src/paragraph.rs:197`, `:931`, and `crates/rdocx-py/src/document.rs:13008`.
- **Actual focused evidence.** Predecessor RED SHA-256 `853a5d0df3b727e57ce2dcf0498f1acf08f3bd58c53c1be64eef8482ecbee392` reports two normalized copies against one at both sizes, after the location, eligibility, unchanged-package, absent-index and proof-disabled checks. Its two separate semantic tests pass. Candidate GREEN SHA-256 `f4f6ef1205603e2435383d11501d343fcd7b6bb36ccfdc7864c6c96227b6560f` reports three passes. The existing related-story comparison exercises present invalid XML, missing part and duplicate ordinary source, with direct and controlled paragraph routes. The focused result leaves the extra assembly discriminator in D2 open. See `crates/rdocx/src/document.rs:85125`, `:85187` and `:93065`.
- **Acceptance still pending.** Shared Native and installed Python runs were underway at this review. The original candidate Mac measurement, integrated reference hashes and remaining F285 numerical acceptance retain their separate protocol and status. This review ran no product code. See `.claude/plans/F-X285-design.md:258`, `:262` and `:267`.
