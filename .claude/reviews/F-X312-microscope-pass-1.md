# F-X312, microscope (all default aspects), pass 1

**Reviewed**: `git diff 43d1ab5f` in the worker
`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x312-claude`,
branch `work/f-x312-claude`, uncommitted (`--working`). 7 files, 646
insertions, 6 deletions. Diff sha256 953f41ab, equal to
`/private/tmp/s961-f312-impl-1/F-X312.patch`. Contract
`.claude/plans/F-X312-design.md`, sha256 ffa547d4 (approved). Product change is
`crates/oxml-opc/src/relationship.rs` only (the helper at :1107-1115 and the
four pushes at :577-594). Test-only changes in `relationship.rs` `mod tests`,
`crates/rdocx/src/document.rs` `mod tests`, `crates/rpptx/tests/integration.rs`
and `crates/rdocx-py/tests/test_core.py`. HLD 04, 10 and 14. Evidence under
`/private/tmp/s961-f312-impl-1`, `RUNS.json` sha256 1093a70f,
`TESTS-ONLY.patch` sha256 4a9563dd, both matching the brief.
The reviewer ran no cargo or wheel build.

**Verdict**: 0 defects, 1 smell, 4 nitpicks

## Defects

None.

## Smells

### S1, the plan's `signature` control row has no evidence and its command selects no signature test
`.claude/plans/F-X312-design.md:230`

The Test plan lists `cargo test -p oxml-opc --lib signature` among the
existing controls that must be "Unchanged on predecessor and fixed". No log,
no `RUNS.json` `native_runs` entry and no progress line records it. The
progress file's control section (`.claude/scratch/F-X312-progress.md:106-109`)
reports only the full `oxml-opc --lib` run, 108 of 108. That run cannot cover
the row. `crates/oxml-opc/src/lib.rs:15-16` compiles `mod signature` only
under `feature = "digital-signatures"`, and `oxml-opc` has `default = []`
(`crates/oxml-opc/Cargo.toml:14-15`). `logs/native-fixed-oxml-opc.log` and
`logs/native-base-oxml-opc-lib.log` hold no `signature::tests` line. The only
"signature" match is `package::tests::later_eocd_signature_in_comment_cannot_hide_real_entry_count`.
So the plan's command as written is vacuous too. It would select that one
package test and no signature test.

The signature relationship transform (`crates/oxml-opc/src/signature.rs:995-1012`)
is a named consumer of relationship parts in the inventory. The risk is low,
because values without tab, LF or CR serialize byte-identically. But a promised
control row has disappeared without a recorded reason. Remedy: run
`cargo test -p oxml-opc --lib --features digital-signatures signature` (and the
`agile-encryption` relationship round-trip checks at
`crates/oxml-opc/src/encryption.rs:1188-1195`, if wanted) on the base and fixed
trees, each with its own target, and record the result. The other option is to
record explicitly that the final `/verify --full` all-features workspace run
discharges the row.

## Nitpicks

- `.claude/plans/F-X312-design.md:229`, the plan predicts that every other
  `oxml-opc` relationship test passes on each mutant. W6 also kills 13
  `fx216_*` tests that depend on the retained source
  (`logs/native-mutant-w6.log`, 17 passed, 15 failed). W6 still fails A2's
  unchanged-source leg and `unchanged_relationship_parts_serialize_byte_for_byte`
  as required. The writer recorded this at
  `.claude/scratch/F-X312-progress.md:160`. It is a prediction miss with no
  effect on discrimination.
- `.claude/scratch/F-X312-progress.md:59`, the progress file says `base/` is
  "Base plus the new tests only (`TESTS-ONLY.patch`, sha256 4a9563dd)". At
  15:10:42 the worker synced the two clippy edits into
  `/private/tmp/s961-f312-impl-1/base/crates/rdocx/src/document.rs:87192` and
  `:87195` (`vec![exact.clone()]`). As a result, Base 43d1ab5f plus
  `TESTS-ONLY.patch` differs from `base/` on exactly those two lines. The mutant
  trees `w1` to `w6` also still hold the pre-edit `[exact.clone()]` form, so
  they differ from the fixed tree at `crates/rdocx/src/document.rs:87192` and
  `:87195` as well as by their mutant diff. None of this matters to an
  outcome. The edits are inside `#[cfg(test)]`. The mutant command builds only
  `oxml-opc --lib`. The base rdocx RED was rerun at 15:10:50, after the sync.
  The record should name the sync and refresh or annotate `TESTS-ONLY.patch`.
- `/private/tmp/s961-f312-impl-1/scripts/runs.py:56`, `product_source` is
  hashed when `RUNS.json` is assembled (15:15), not when the wheel is built. So
  `wheel_builds.fixed.product_source` records `document.rs` af421fb6 and the
  same `tree_sha256` (ccf25384) as fixed2, although wheel 2346765a was built
  at 15:00 to 15:02 from the pre-edit file. `wheel_builds.base` has the same
  problem. `patch.note` states the real order, and the difference is test-only,
  so no conclusion changes. But this field is not as-built provenance.
- `crates/oxml-opc/src/relationship.rs:1688`, A1 compares reread items with
  `zip`, which ignores a length mismatch. The plan's A1 row says the items are
  equal. Comparing the two vectors directly would also reject a dropped record.

## Checks performed and not found

- **correctness, `escape_relationship_value` and `to_xml`**: there is no
  double escaping. `quick_xml::escape::escape` (0.41.0 `src/escape.rs:115-117`,
  the only `quick-xml` in `Cargo.lock:1452-1453`) runs first and introduces
  no tab, LF or CR. The three `replace` calls then add `&#9;`, `&#10;` and
  `&#13;` after `&` has already been escaped. The `(&[u8], &[u8])` tuple
  (`src/events/attributes.rs:416-435`) and `push_attr` (`src/events/mod.rs:318-325`)
  copy the bytes between double quotes with no further transformation. `"` is
  already `&quot;`, so all four attributes are well-formed. `CRLF` becomes
  `&#13;&#10;` because each `replace` is per character. The source-preserving
  early return stays first (`relationship.rs:555-559`). The root `xmlns` push is
  unchanged. `parse_relationship`, `relationship_xml`, `rebind_for_import` and
  `merge_for_import` are unchanged. The diff has exactly two non-test hunks.
- **byte stability**: for a value without tab, LF or CR, the old path
  (`From<(&str, &str)>` applies `escape`) and the new path
  (`escape(..).replace(..)` with no match) give identical bytes for every
  attribute. The A3 pin was printed equal to the literal in
  `relationship.rs:1738-1744` on both the predecessor
  (`logs/native-base-oxml-opc.log`) and the fixed tree
  (`logs/native-fixed-oxml-opc.log`). The reviewer checked this by string
  comparison.
- **tests, RED and GREEN**: oxml-opc base exit 101, with all 7 A1 written
  forms missing, all 7 rereads spaced and both A2 post-edit legs failing. The
  A2 unchanged-source leg and A3 pass. rdocx base exit 101 with 80 mismatches,
  13 legs times 6 samples plus the two A6 legs, including
  `Other("authored hyperlink relationship was lost")` and Flat OPC written form
  `false`. rpptx base fails only at `integration.rs:18042`, with the left side
  `a b`. The setup asserts pass, so A7 (a) is GREEN on the predecessor. Python
  `red-base` is 5 failed and `ws_controls` passed. Fixed is GREEN on every
  native command and on `green-fixed2`, 6 of 6. The mutant trees equal the fixed
  `relationship.rs` with each `MUTANT-wN.diff` applied. The reviewer applied
  each diff to a copy of the fixed file and compared, and each diff's sha256
  matches `RUNS.json`. W1 to W5 each fail only the predicted test
  (31 passed, 1 failed). W4 fails the A3 byte pin. W5 fails only A3's four
  literal-read legs. W2 fails only the `Type` sample. W3 fails only CRLF.
- **the writer's noted discrepancies**: W1 failing the A2 `c&#10;d` leg is the
  expected result, because A2 holds an LF reference and is in the same test
  function. W6's extra `fx216_*` kills are N1 above. The Python `ws_routes` RED
  stopping at the cell is acceptable. A single pytest leg stops at its first
  assertion. The reviewer confirmed from the base inventory rerun
  (`logs/whitespace-inventory-base.json`) that all 36 whitespace rows for
  `related`, `header`, `footer`, `footnote`, `endnote` and `comment` raise
  `RdocxError: authored hyperlink relationship was lost`. The native A5 leg
  shows the same refusal.
- **provenance**: separate targets were used for `base`, `fixed`, `w1` to
  `w6`, `base-py`, `fixed-py`, `fixed2-py` and `checks`. Each native log
  compiles from its own tree path. The installed `.so` equals the wheel member,
  f7bb5891 for base wheel 4eb720c7 and 9f853586 for fixed2 wheel a54c0b05, as
  recomputed by the reviewer. fixed2 was built from 15:12:04 to 15:13:22, after
  the 15:10:30 `cfg(test)` edit, with a fresh 174-crate compile. The fixed
  rdocx test binary is dated 15:11:05, after that edit. Pytest imported the
  venv extension in every run.
- **F-X311 deltas**: the reviewer recomputed these from the raw files against
  `/private/tmp/s961-f311-impl-1/logs`. A2 digests change in exactly six rows,
  `direct` and `block_control` for `a\tb`, `a\nb` and `a\rb`. Only
  `document_rels_sha256` and `reread_urls` change, and each reread is exact.
  All 16 `document_xml_sha256` values are equal, and both fixed runs agree. The
  URL inventory changes in exactly six `valid` rows. The three
  `body_direct_fresh` rows change only `reread`. The three `header` rows go from
  `RdocxError` with unchanged bytes to `Run`, "changed, reopens" and an exact
  reread. The import inventory differs only in its module path. The fixed2
  outputs equal the fixed1 outputs apart from `module`. In the whitespace
  inventory every non-space writer row returns and rereads exact. Space rows and
  `tooltip_tab` are equal. Importer rows differ only in diagnostic object
  addresses.
- **rpptx and Flat OPC legs**: A7 (a) checks the slide relationship part bytes
  after `write_to` and after reopen and `to_bytes`. (b) checks the shape
  address, both slide targets and `validate()`. Flat OPC writes relationship
  parts through `to_xml` (`crates/rdocx/src/flat_opc.rs:455-470`). A4 checks
  both the embedded decimal form and the reread.
- **HLD text**: the three inserted passages in
  `docs/hld/04-opc-and-packaging.md:608-613`,
  `docs/hld/10-bindings-spec.md:1828-1831` and
  `docs/hld/14-development-backlog.md:9369` equal the plan's HLD impact quotes
  after whitespace normalization, and no HLD text was removed. Each is true to
  source. All four attributes go through the helper. Readers still normalize.
  Flat OPC and every route are covered by A4, A5 and A8 to A10.
- **release-family note**: it is recorded at
  `.claude/scratch/F-X312-progress.md:169-177`. It matches
  `.claude/commands/release.md:15-21` and `crates/oxml-opc/Cargo.toml:5`
  and `:12`.
- **adjacent regressions**: the reviewer examined every relationship `to_xml`
  consumer outside `oxml-opc`. `comparison.rs` compares two `to_xml` outputs
  symmetrically. The `redaction.rs:1752-1758` post-scan sees the same result as
  before for a tab selector, because before the fix the reread value was
  already a space. `retarget_import_relationships`
  (`crates/rpptx/src/lib.rs:16030`), the chart candidate and the layout splice
  parse with normalization and compare items. `rebind_for_import` still refuses
  control characters (`relationship.rs:306-318`), as the plan records. No other
  hand-written `Relationship` writer exists in `rdocx`, `rpptx`, `oxml-sml` or
  `oxml-chart` source. The signature transform has its own writer.
- **panics**: the product code adds no `unwrap`, indexing or arithmetic.
  `unwrap` appears only in tests.
- **ooxml**: attribute order stays `Id`, `Type`, `Target`, `TargetMode`. The
  default namespace write and the element shape are unchanged. There is no
  `capture_element` involvement.
- **structure**: one private free function, no trait, generic, wrapper, flag,
  file, module or crate edge. `oxml-opc` gains no `oxml-core` dependency. Test
  placement matches the plan at `relationship.rs:1670` and `:1730`,
  `document.rs:87048`, `integration.rs:18003` and `test_core.py:15123`.
- **contract**: A1 to A13 each have a test or a recorded diagnostic. No
  rdocx, binding, stub or error-mapping change exists. The scoped checks in
  `logs/checks.json` (fmt, strict clippy with `--all-features`, `oxml-opc --lib`,
  `prose_check.py`, `git diff --check`) all exit 0. The hash harness and the
  workspace, WASM and installed-suite runs are final-gate items and remain
  pending, as the plan states.
