# F-X307, stale ten-slide container pin repair, pass 1

**Reviewed**: commit `bb285c326319ba3a061f38255d1d4f4b789da342` on `work/f-x307-pin-claude`, worktree `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x307-pin-claude`, parent `c0241637caa33982de8bad7a9a3b11645feebd3c`. One file, `crates/rpptx/tests/integration.rs`, +1 -1, the value of `F116_CURRENT_ARTIFACT_SHA256` at line 9638. `git diff c0241637 bb285c32` and `git show --format= bb285c32` are byte identical to the frozen `fix.diff` and to `commit.diff`, all sha256 `ae3bf54c2b9fc15b24af40fd0056603d13437f47c333d1b51675f2fe25491896`, equal to `fix.diff.sha256`. The committed blob hashes to `0a546c663e445c566ffa0bd2bc3e0be2ec2412737ae6f7707d49cfed7dc74347`, equal to `logs/integration-rs-fixed.sha256` and `logs/integration-rs-restored.sha256`. The parent blob hashes to `d1820e7f…`, equal to `logs/integration-rs-before.sha256`. The worktree is clean. The workspace was not built for this review. One standalone two-dependency helper was built, see Check 2.
**Verdict**: 0 defects, 0 smells, 2 nitpicks

## Contract read

- `.claude/plans/F-X307-design.md:318-324`, the Stored policy table. An ordinary part is Stored only when its extension and resolved MIME match one row (png, jpg or jpeg, gif, webp, tif or tiff, mp4). Everything else stays Deflated.
- `.claude/plans/F-X307-design.md:600-606`, D-F307-2. A full PPTX or DOCX container SHA pin moves with a receipt proving the member set is unchanged, every inflated member is byte identical and only compression methods and container sizes differ.
- `docs/sprints/CURRENT_SPRINT.md:327-329`, the routing record. The missed `F116_CURRENT_ARTIFACT_SHA256` pin is repaired as an F-X307 test-only change with independent review, and `F116_ARTIFACT_SHA256` stays unchanged.
- Bisect `s961-tenslide-1/RESULT.json`. Last pass `3839e847` (F-X289) with `83a81fa7…`, first fail `03701b9c` (F-X307) with `5d4936fc…`, classified as a stale pin of a declared output change.

## Check 1, the diff

- `logs/diff-shape.log` and my own `git diff --numstat` agree on `1 1 crates/rpptx/tests/integration.rs`.
- The changed line is `-"83a81fa7104e68df9737168792d74d0f362329bb23fee8debc7df7dac4f5e64b"` to `+"5d4936fccd9c7b4d4313fd39ae546f367b9a54198dc6ef4db22f09a58d5a3eb4"`.
- `F116_ARTIFACT_SHA256` at lines 9635-9636 is `d36da6e8…` in both parent and commit.
- `git grep` at the commit finds `F116_CURRENT_ARTIFACT_SHA256` used once, in the assertion at line 14828. The other remaining mentions of either digest are historical review records (`F-X205-integration-correction-pass-13.md:37`, `F-X308-microscope-pass-2.md:78`), which correctly stay as written. No other test or harness key pins either digest.

## Check 2, the candidate container

All Python ran with `-I` from a scripts directory in the session scratchpad, with the artifact path passed as an argument.

- `artifacts/red-candidate-5d4936fc.pptx` hashes to `5d4936fccd9c7b4d4313fd39ae546f367b9a54198dc6ef4db22f09a58d5a3eb4`, size 44637, equal to the new pin. `testzip()` is clean. It has 60 members with unique names, methods 0 and 8 only.
- `logs/red-candidate-members.json` equals my own per-member table (name, method, sizes, inflated sha256) for all 60 rows.
- No pre-F-X307 artifact survived. The bisect receipt's old path `/private/tmp/s961-tenslide/tmp-mainkeep/rdocx-f116-validation-85199-0.pptx` is gone, and a hash search of the custody tree and `/private/tmp` found only the RED candidate.
- **Rebuilt from the claim, exact.** I rewrote the candidate at the raw ZIP level, changing only the two Stored members. Each was Deflated with the producer's own encoder, method set to 8, version made by and version needed set to 20, and compressed size, local offsets and the central directory recomputed. Every other header byte, name, extra field, timestamp, CRC, attribute and member body was copied unchanged. The encoder is `flate2` 1.1.9 over `zlib-rs` 0.6.7, the versions in `Cargo.lock`, at `Compression::default()`, the level `zip` 9.0.3 uses when none is given (`zip-9.0.3/src/write.rs:1648`). It was a standalone two-crate binary built offline in the scratchpad and removed afterwards. The result is 42019 bytes with sha256 `83a81fa7104e68df9737168792d74d0f362329bb23fee8debc7df7dac4f5e64b`, exactly the old pin. Stock zlib 1.2.12 at levels 1 to 9 does not reproduce it (thumbnail 1442 to 1508 bytes, PNG 64 bytes, against 1449 and 69 from zlib-rs), so the match depends on the real encoder and is not a coincidence of the method.
- Zipfile comparison of the rebuilt old container against the candidate. Both have 60 members, the same names in the same order, and all 60 inflated payloads identical. The only field differences are on two members.
  - `docProps/thumbnail.jpeg`, method 8 to 0, compressed size 1449 to 4067, versions 20 to 10.
  - `ppt/media/image1.png`, method 8 to 0, versions 20 to 10. Its compressed size is 69 under both, which is why the bisect receipt lists no size change for it.
- Size accounting closes. 44637 - 42019 = 2618 = 4067 - 1449 + 0. This also matches `container-delta-receipt.json`.
- Policy match. `[Content_Types].xml` resolves `jpeg` to `image/jpeg` and `png` to `image/png` by Default, with no Override for either part. Both are ordinary parts, so table rows `jpg or jpeg` and `png` select Stored. The remaining members are `xml`, `rels` and one `bin` with the printerSettings MIME, all non-table rows and all still Deflated. Only those two members are Stored, as the table requires.

Because the old digest is reproduced exactly from the new container by reversing only the method choice, the pin change carries no hidden content, ordering or metadata delta. This is the receipt D-F307-2 asks for, now verified byte for byte rather than by member comparison alone.

## Check 3, the pin does not mask a regression

`crates/rpptx/tests/integration.rs:14816-14870`

- Before the SHA assertion the test builds the deck and runs `assert_f116_deck_structure`, which asserts `validate().is_empty()` among its structural checks.
- After it, the test reopens through `Presentation::from_bytes`, asserts 10 slides, reruns `assert_f116_deck_structure` (validation included) on the reopened deck, opens the OPC package, and checks `<cp:revision>`, 10 slide relationships, 3 image relationship scopes and exactly 1 `/ppt/media/` part.
- RED stops at the SHA assertion, so those later checks are not shown there. They do run in GREEN, `logs/green.log`, `1 passed` with exit 0. Nothing in the test was removed or loosened. The only edit is the expected value.
- The F-X307 inflated payloads are unchanged (Check 2), so the reopen and structure checks see the same model content as before F-X307.

## Check 4, the logs

- `logs/red-attempt0-flag-splitting.log`, exit 1, cargo rejected a single `--locked --offline --jobs 2` argument and no test ran. RUNS.json records it as superseded.
- `logs/red.log`, exit 101, panic at `integration.rs:14828:5`, left `5d4936fc…eb4`, right `83a81fa7…64b`. The printed candidate digest equals the left value and the preserved artifact.
- `logs/green.log`, `Compiling rpptx`, `1 passed; 0 failed; 0 ignored; 0 measured; 457 filtered out`, exit 0.
- `logs/full-integration.log`, header `RDOCX_PPTX_CORPUS_DIR=/Users/atulsharma/Documents/projects/tensorbee/rdocx/corpus/pptx`, `433 passed; 0 failed; 25 ignored; 0 filtered out`, exit 0, with `ten_slide_write_api_deck_validates_and_reopens ... ok`. It did not recompile (`Finished … 0.07s`), so it ran the GREEN binary, and the ten-slide pass proves that binary held the new pin. `logs/corpus-pptx-before.sha256` and `logs/corpus-pptx-after.sha256` are byte identical over 50 files, so the corpus was read only. This matches the bisect's `head-fix-full-integration.log` count of 433/0/25.
- `logs/full-integration-no-corpus.log`, 432/1/25, the only failure `fx216_two_frozen_corpus_merges_preserve_inputs_counts_and_current_graphs` at line 36087 on a missing frozen corpus. This is the known worktree environment gap, superseded by the corpus run.
- `logs/control-old-pin.log`, exit 101. It shows `Compiling rpptx`, and its right value is `83a81fa7…`, the edited value. It was rebuilt.
- `logs/control-flipped-digit.log`, exit 101. Its header shows the edit to `…3eb5`, it shows `Compiling rpptx`, and its right value is `…3eb5`. It was rebuilt. A one-digit change fails, so the comparison is exact, not a prefix match.
- `logs/green-after-restore-stale-binary.log`, exit 101. There is no `Compiling` line, it finished in 0.07s, and its right value is still `…3eb5`. That is the flipped-digit binary rerun after a `cp -p` restore kept an older mtime, exactly as RUNS.json reports. The writer marked it invalid and did not accept it.
- `logs/green-after-restore.log`, exit 0, `Compiling rpptx`, `1 passed`. This is the accepted GREEN and it followed a real rebuild. A pass is only possible with the pin equal to `5d4936fc…eb4`, and the restored file hash equals the committed blob.
- `logs/fmt-check.log`, exit 0.
- The tmpdir records show `tmpdir-after-cleanup.txt` byte identical to `tmpdir-before.txt`. The 120 `rpptx-issue435-*` directories present now belong to pids 20069 and 26644 from 08:32 and 08:35, before this run, and are the logged hygiene finding, not this writer's residue. The writer's target `/private/tmp/rdocx-s961-f307pin-claude-target` is gone.

## Check 5, the commit message

- Subject `F-X307, pin the Stored-media ten-slide container digest`, matching `F-XXX, short title`.
- Trailers `Tests, …` and `Harness, unchanged, test-only change` are present as the last two lines.
- No `Co-Authored-By` or other attribution line. No em-dash or en-dash byte.
- `python3 scripts/prose_check.py --commit-msg` from the canonical repo reports 0 violations, both on `commit-msg.txt` and on the message extracted from the commit. The two differ only by git's trailing newline.
- Its factual claims hold. The integration commit is 03701b9c, the sizes are 42019 to 44637, there are 60 members with exactly those two Stored, and `F116_ARTIFACT_SHA256` is unchanged.

## Defects

None.

## Smells

None.

## Nitpicks

- `commit-msg.txt:3-5`, the body has two paragraphs. `.claude/WORKFLOW.md:449-458` gives the format as one paragraph, and the F-X291 pin precedent `88f5d987` uses one. The second paragraph could be folded into the first without losing anything.
- `RUNS.json` and the logs record results but not the cargo command lines, apart from the control headers naming the pin value. The test filter can be inferred from `457 filtered out` and the binary name, and nothing rests on it, but recording the command would make each log self-describing.

## Not found

- correctness: no finding. The new value is a 64-character lowercase hex string matching the artifact and the exact rebuild.
- contract: no finding. D-F307-2 asks for the pin to move in the labelled behaviour commit. It was missed there, and this separate repair is the route the sprint record sets at `CURRENT_SPRINT.md:329`. The receipt it asks for is satisfied exactly.
- panics: not applicable, the change is test-only and adds no code path.
- ooxml: no finding. Member names, order, CRCs, timestamps and attributes are unchanged. Only the two policy-selected media members changed method.
- tests: no finding. RED, GREEN, two discriminating controls and a full 433/0/25 integration run. The stale-binary run was caught and excluded.
- structure: no finding. No new helper, module, file or binary.
- process: the commit was made before this review, whereas the F-X291 repair was reviewed uncommitted. The branch is unintegrated and the routing record requires only independent review, so this is not a finding.
