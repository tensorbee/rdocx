# F-294, all aspects, pass 2

**Reviewed**: Working diff on `work/f-294-codex` at `6cd12e4ab2c95d7915ecb86d7cc6cfa984cc55ab`. Twelve files, 1,261 insertions and 61 deletions. Diff SHA-256 `a16068f6cea682617329a56b58495eef0c39e32a191063963b3fbd8d8140848c`.

**Implementer**: Codex, F-294 worker.

**Reviewer**: Codex, independent `close_audit` session.

**Verdict**: 1 defect, 0 smells, 0 nitpicks.

## Defects

### D2, whole-paragraph text replacement publishes crossed permission ranges

`crates/rdocx/src/paragraph.rs:1135`

The retention scan collects starts and ends into independent encounter-order lists at line 3349. The setter emits every start before the replacement run and every end after it at lines 1135 and 1145. Two valid disjoint pairs in one paragraph therefore become start 1, start 2, end 1, end 2. The checked inventory rejects that order at `crates/rdocx/src/comments.rs:631`. The setter does not detect or refuse the unrepresentable migration before it publishes the paragraph.

I reproduced this in an ordinary unprotected document through the exact installed Python wheel. Before replacement an unrelated checked edit accepted the two disjoint pairs. Text replacement succeeded and save and reopen retained the now-crossed endpoints. The same unrelated checked API then refused because the markers cross. A properly nested pair control retained its original valid order and remained usable after the same replacement. Keep valid checked ordering across text replacement, or refuse atomically if the existing range placement cannot be represented. Exercise both the disjoint and nested cases with a subsequent checked range operation.

## Smells

Zero findings.

## Nitpicks

Zero findings.

## Acceptance evidence

- D1 is resolved for the earlier inputs. The admitted inline rule at `crates/rdocx/src/comments.rs:221` and the active revision header qualification at line 234 are shared by the census, marker span selection and paragraph retention. The qualified scan at line 317 counts permission positions on its own admitted run axis. The exact regressions preserve unrelated opaque XML during authoring, moving and removing a real pair, reject shifted placements before publishing, and exercise direct, hyperlink, SDT and active revision owners. My exact installed opaque-pair control allocates the same ID as the clean input and does not promote the opaque atom during replacement.
- The add and move routes compare the staged physical owner and both run bounds at `crates/rdocx/src/comments.rs:990` and `:1314`. The actual scoped cases retain qualified principal and range metadata, preserve compatible row columns and refuse the narrower grid and partial extent without changing bytes. The separate loose writer still accepts its existing arbitrary groups. D2 concerns paragraph replacement with more than one admitted pair.
- The three exact named Rust tests passed in `/private/tmp/rdocx-s99-f294/pass1-verified-bounds-green.log`. Affected strict Clippy and the exact installed Python smoke passed. The independent runtime probe used wheel SHA-256 `91cc34477ecadbdaaef847ed3fee7b20e8f56857d81e8cd00f8e0ff1a6c10b58`.
- The source-built A294-2 replay regenerates the exact three retained Word input digests, covering read-only everyone, forms everyone and read-only nonmatching editor. The already reviewed native save evidence still applies. Integrated gates and capability-row closure remain separate.

## Not found

- **Correctness and contract.** No additional finding in the reviewed opaque owner recognition, checked bound and grid placement, related part custody, or protection settings composition.
- **Panics and OOXML.** No newly reachable panic or independent namespace and child-order issue identified for the bounded remediation. D2 affects marker ordering.
- **Tests and structure.** The existing cases distinguish the prior opaque and malformed-owner failures. The disjoint admitted pair is a separate missing discriminator.
- **Hygiene.** The only observed untracked worktree file before this report was the prior required review. The checked temporary files hold active sprint evidence.
