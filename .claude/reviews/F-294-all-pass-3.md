# F-294, all aspects, pass 3

**Reviewed**: Working diff on `work/f-294-codex` at `6cd12e4ab2c95d7915ecb86d7cc6cfa984cc55ab`. Twelve files, 1,390 insertions and 76 deletions. Diff SHA-256 `c52ea1ac4b7b8cd1dc317eb07fe5069e3aebce1e27b134be582259bf4be25f4b`.

**Implementer**: Codex, F-294 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D2, text replacement can still cross a permission pair with a bookmark pair

`crates/rdocx/src/paragraph.rs:3354`

The new preflight protects permission endpoints from reordering relative to each other. It ignores other retained range families, although the checked inventory uses one stack across families at `crates/rdocx/src/comments.rs:619` and `:640`. The writer groups starts and ends by family at `crates/rdocx/src/paragraph.rs:1128` and `:1138`, so an originally compatible pair can cross when its relative order with a bookmark changes.

I reproduced this on the exact installed pass 3 wheel in unprotected packages. A bookmark enclosing a permission pair, a permission pair enclosing a bookmark, and a disjoint bookmark followed by a permission pair each passed checked authoring before replacement. Text replacement then succeeded and save and reopen produced bookmark start, permission start, bookmark end, permission end in every case. Afterward, an unrelated checked edit refused with the crossed-identities error. A single permission pair accepted the replacement and remained usable. Preserve compatible endpoint order across retained families when a permission pair participates, or refuse atomically when the replacement cannot represent that order. Include mixed nesting and disjoint cases and a positive ordinary control.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Acceptance evidence

- The original D2 cases with permission markers alone are resolved. The new scan refuses before staging if replacement would move a qualified permission start ahead of a preceding permission end. The prior exact Rust and installed Python runs failed on unexpected success. The current tests pass for disjoint ranges in one paragraph and the end/start boundary whose partners are in other paragraphs. They preserve the nested permission case, live XML and held binding handle access. D2 remains for relative order across range families.
- D1 stays resolved. The physical owner, qualified inline path and validated active revision headers remain the same across inventory, move, remove and retention. The exact tests cover opaque source preservation on unrelated authoring and movement, qualified linked and nested markers, and shifted position refusal. The ownership and geometry logic otherwise did not change for pass 3.
- The exact `/private/tmp/rdocx-s99-f294/pass3-named-green.log` has three passing named Rust tests. Five adjacent protection and range tests, affected strict Clippy and the exact installed runtime and typing witness also passed. The independent mixed-family probe used wheel SHA-256 `ba641c3c96624803592229a27324319664a46efeeaa3ab3063d385c2269885ed`. The three A294-2 source-built native input digests match the retained Word input identities. Final integrated qualification stays separate.

## Not found

- **Correctness and contract.** No other issue identified in the reviewed permission-only order refusal, admitted owner, pair span and column checks.
- **Panics and OOXML.** No additional reachable panic or namespace issue identified. The remaining D2 affects physical range marker ordering.
- **Tests and structure.** The new tests discriminate the original permission-only failure and exercise the positive nesting control. Mixed coverage remains necessary.
- **Hygiene.** Only the two required prior reviews were untracked before this report. Inspected scratch files support open native and review gates.
