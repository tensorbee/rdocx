# F-X306, microscope, pass 1

**Reviewed**: the uncommitted diff of worker `rdocx-s961-f-x306-claude`, branch
`work/f-x306-claude`, Base 2107127b. 9 files, +1808 and -68:
`crates/oxml-pdf/src/{image,lib,writer}.rs`,
`crates/rdocx-layout/src/engine.rs`, `crates/rdocx/src/document.rs` and HLD 03,
08, 12 and 15. `git diff | shasum -a 256` gives abe0a3fe...40461, equal to the
frozen `F-X306-worker.diff`. The custody `fixed/` copies differ from the
worktree only in two test type aliases in `writer.rs` (clippy
`type_complexity`), so the hash and golden runs at 08:21 cover the reviewed
product source.

**Contract read**: `.claude/plans/F-X306-design.md` with the adopted
clarification r4 (695c76c1), the F-X301 and F-X300 notes, both
`F-X306-finite-whole-contract` reviews, the F-X286 section "S96.1 F306
DeterministicEngine composition amendment", the F-X305 plan, the four
composition clarification reviews and the custody RUNS.json, logs, RED patches
and progress file. This is pre-composition review, so the F-X301 items r4 holds
are out of scope.

**Verdict**: 0 defects, 3 smells, 5 nitpicks

## Defects

None.

## Smells

### S1, HLD 03 gives the wrong reason why held results never change
`docs/hld/03-architecture.md:2151`

The new text says held results never change "because the engine republishes
into new page `Arc`s only". The implementation does the opposite on a
compatible miss. `engine.rs:6606` to 6614 restores the retained final page
`Arc`s into the new result, and A306-2 asserts exactly that sharing
(`document.rs:98624`, `Arc::ptr_eq(&held.layout.pages[0], &warm.layout.pages[0])`).
Held output is safe because restored pages are shared immutably and
`canonicalize_layout_fonts` rewrites only through `Arc::make_mut`
(`engine.rs:8646`), which copies a shared page before writing. The conclusion is
right and the stated mechanism is false. A later reader who trusts the HLD and
adds an in-place page edit to a "new" `Arc` would corrupt held output.

### S2, the A306-5 RED never observes the repeated-logo Base values
`crates/oxml-pdf/src/writer.rs:5067` to 5080

`fx306_count_real_completed_work` asserts work counts on the F-X305 fixture
first, with no semantic precondition in that leg (no cross-mode output equality
or placement check precedes the `(4, 2, 4, 0)` assertion at `:5069`). The Base
RED in `logs/025-red-base-dedup-work.log:117` to 120 stops there with
`(7, 5, 10, 0)`, so the logo leg at `:5083` onward never ran on Base. The r4
table values for the logo on Base (9 decodes, 9 XObjects, 0 SMask, 9 raw
compressions, 0 proofs in every mode) are therefore source counterfactuals, not
observed RED. The GREEN logo values 1, 8 and 1 are observed (`logs/081`). The
plan rule "Public success and full semantic checks precede the intended
old-source work failure" (`F-X306-design.md:96`) is met only by the logo leg.
Moving the F-X305 cross-mode equality ahead of its counts, or recording a Base
characterization of the logo leg, would close this.

### S3, A306-2 lifecycle legs are incomplete or vacuous
`crates/rdocx/src/document.rs:98730` to 98735

- The "consumed staged failure" leg runs `try_replace_all_expected_owned` on
  `staged.clone_for_staging()`, whose deterministic slot is `None` (asserted a
  few lines earlier). It only checks `is_err()`, so it cannot observe the plan
  rule that a consumed failure drops a moved engine (`F-X306-design.md:176`).
  The code is correct by inspection at `document.rs:52236` and 52730, where the
  `origin` drops on the `Err(mismatch)` arm.
- The pre-input failure rule (`F-X306-design.md:166`, F-X286 amendment line
  487, "pre-input failure preserves a not-yet-taken prior successful slot") has
  no control. The writer discloses it as unreached "for a facade document in
  this fixture". It is reachable in a crate test: `build_layout_input` calls
  `extract_embedded_fonts` (`document.rs:55623` to 55631), which returns
  `Err("font table is unmodeled")` and other embedded-font errors, and crate
  tests already mutate model state directly (the issue290 tests near
  `document.rs:59055`). The implementation order is correct
  (`build_layout_input` at `document.rs:30107` precedes the `take()` at 30116).
- The plan's A306-2 row (`F-X306-design.md:251`) also lists alias changes,
  the empty caller-font route and nonconsuming failed staging. None has a leg.
  The empty caller-font route reaches the same `cached_deterministic_layout`
  through `layout_with_font_policy` (`document.rs:30154` to 30155), so its risk
  is low, but the omission is not disclosed.

## Nitpicks

- `docs/hld/08-rendering-spec.md:375`, "16-bit ... take the old raw
  compression path" is inaccurate. The ordinary decoder rejects bit depth other
  than 8 (`image.rs:178`), so a 16-bit PNG keeps the old omission. The test
  fixture labelled `"sixteen-bit"` (`image.rs:2797`) is an invalid-decode
  fixture that never reaches the proof. The wording is inherited from
  `F-X306-design.md:228`.
- `docs/hld/08-rendering-spec.md:347`, "An unused or shadowed invalid source
  gets no name". A shadowed invalid source shares its `FontId` with the valid
  last source, and that `FontId` is named (`F0` for 42 in the duplicate leg). It
  is the source, not the ID, that goes unnamed.
- `crates/rdocx-layout/src/engine.rs:24482`, "Old held output is untouched"
  compares `warm.pages[0]` with `first.pages[0]`, which the test already proved
  `Arc::ptr_eq` at `:24472`. The assertion cannot fail.
- `crates/oxml-pdf/src/image.rs:403`, the proof's `chunks` list grows by
  infallible `push` for every chunk before any kind check, about 24 bytes per
  12-byte chunk. Plan line 225 asks for fallible reservations only for the IDAT
  copy and filtered buffer, so this is conformant, but an early decline on the
  first non-IDAT kind would avoid the scratch.
- `crates/rdocx-layout/src/engine.rs:28460`, the existing per-field capacity
  roster has a font trace leg and no `result_font_ids` leg. The exact delta
  assertion in `fx306_cached_pages_require_final_font_map` (`:24488` to 24499)
  covers the charge, so this is placement only.

## Writer claims checked against assertions and logs

- **RED then GREEN.** A306-1 RED `logs/023:14` to 17, `/F42` and `/F9` against
  `/F0` and `/F1` after binding and paint checks. A306-4 RED `logs/023:7` to
  10, qualified fixtures not passed through after pixel equality. A306-2 RED
  `logs/024:203`, the page reuse assertion after warm and cold, PDF and held
  checks. A306-3 RED `logs/025:110` to 113, `/Im0_3` resolves to object 17, not
  A's 13, after cross-mode equality and the name roster. A306-5 RED
  `logs/025:117` to 120 and `:313` to 316 (constructions 4 against 1), with S2
  above. GREEN in `logs/080` and `logs/081`.
- **RED variants.** All four patches only add lines (zero removals). The r4
  patch adds a `#[cfg(test)]` constant and thread-local roster in `writer.rs`
  and `image.rs` and one `#[cfg(test)]` counter at the Base miss constructor,
  the same position as the GREEN counter. These are inert to product
  behaviour. Accepted.
- **F-X305 assertions.** `writer.rs:4464` to 4466 and `lib.rs:1441` to 1442
  match r4 lines 334 and 335 verbatim in value and message intent. No other
  F-X305 value moved.
- **L8.** `document.rs:83882` is `(vec![1, 1, 0, 1], vec![2, 2, 0, 2])` with the
  comment naming both engines. `logs/mut-M9-on-L8.log` shows the old pin passing
  under the no-retention mutant and `logs/mut-M9-no-retention-on-L8-new.log:177`
  shows the new pin failing.
- **Mutants.** M1 to M11 and D1 to D6 fail at the expected assertions in their
  logs. M6, M8 and M11 first survived and were killed after added legs (r2
  logs). M8 is killed only by a synthetic `DecodedImage` with alpha, because a
  real RGBA PNG is already declined by the IHDR colour type. D6 fails only under
  `--features parallel`, where the window route exists, and also breaks three
  F-X305 cross-mode tests. M12 survives (`logs/mut-M12...:17`) and
  `logs/021:48` shows Base also does not restore the changed-map page, so the
  guard is defensive as the plan permits (`F-X306-design.md:198`).
- **Harness.** `logs/052` 49 entries match and `logs/053` 7 pixel buffers match
  on the dedup source. I confirmed the HLD 12 cause independently. The sample
  PNGs are all colour type 6. `proposal.docx` holds two byte-identical header
  PNGs (sha256 c5c5a5f7...), but `proposal.pdf` and `letter.pdf` contain no
  image XObject, and `feature_showcase` and `report` each draw three distinct
  images, so no sample draws one identity twice.
- **Gates.** `logs/080:1003` integration 588 passed, `:2241` rdocx lib 1211
  passed, `logs/081` fmt and strict clippy exit 0, oxml-pdf lib 140 in both
  feature modes, prose 0 violations. `logs/041` rdocx-layout lib 439, and
  `engine.rs` is unchanged since.

## Challenge results

- **Dense font names.** `font_names` keys are exactly the `layout.fonts` IDs
  with `prepared_fonts.contains_key`, the same predicate that fills `font_refs`
  (`writer.rs:507` to 520, the ref loop at `:509` and the name map from `:514`). So the dictionary index `font_names[font_id]` at
  `:1031` cannot panic and the emitter guard at `:1828` and `:1877` admits the
  same set the old `font_refs.contains_key` did. A grep finds no other
  `set_font` or `F{}` producer in the writer. No carrier can bind a wrong name.
- **Image identity.** `find_image` (`writer.rs:1375`) requires equal MIME,
  equal route and full byte equality on both the bucket and linear paths. The
  digest is only a key. Buckets are `Vec`s in publication order, and the
  `HashMap` is never iterated for output. `enroll_image` sets the whole index to
  `None` on any decline (`:1432`), and the digest is skipped once it is `None`,
  so no partial index exists. The forced collision gives 18 comparisons, which
  I recomputed by hand for window off. Invalid decodes publish nothing.
- **Lookup placement.** Serial walk `:655`, fallback `:630` to 631 and last
  unpaired `:635` pass `None` and look up before `decode_job`. The window pair
  passes both decodes and looks up in `record` after them (`:617` and 620 to
  626). Each mode's PDF is asserted equal to window off within each build, and
  the window-off route is the same code in both feature builds.
- **Predictor proof.** Checked arithmetic, exact signature, IHDR then
  consecutive IDAT then empty terminal IEND, colour 0 or 2, depth 8,
  methods 0, `i32` dimensions, alpha `None`, exact output plus a sentinel slot,
  full input consumption, Adler checked, filters 0 to 4 and per-row equality
  with the ordinary pixels. Multi-IDAT is covered by a three-way split. The
  emitted dictionary uses `PngOptimum`, `Colors`, `BitsPerComponent 8` and
  `Columns`, with no SMask.
- **Deterministic engine slot.** Taken only after `build_layout_input()?`,
  dropped on any error or unwind, put back only after `Arc::new(layout)`, with
  the engine lock always taken after the completed-cache lock and never held
  across layout. Three struct literals initialise `None`. The origin carries it
  and `finish_staged_candidate` swaps it for all five callers (commit at
  `:29378` plus `:36242`, `:36286`, `:52248` and `:52749`), which the signature change forces.
  Role-specific transfers are untouched. `invalidate_layout` keeps it, as the
  plan requires.
- **RestartCache.result_font_ids.** Capacity is charged with `font_trace` and
  the inline growth through `size_of::<RestartCache>()` (`engine.rs:8860`). The
  fast route's identity map and the canonical route's `order` share one meaning,
  local index to persistent ID.
- **HLD.** HLD 08 and 15 match the code apart from N1 and N2. HLD 12 is
  accurate. HLD 03 has S1.

## Not found

- **correctness**: no wrong logic in identity, naming, proof or slot lifecycle.
- **contract**: the diff implements sections D, E, R, I and P and r4 C1, C2 and
  the L8 note, and nothing more. The C6 overlay pieces, the census and the
  F-X301 composition items are correctly absent and listed as held.
- **panics**: no reachable `unwrap`, index or overflow on untrusted input in the
  new product code.
- **ooxml**: no OOXML change. PDF dictionaries are well formed.
- **structure**: no new trait, generic, crate, module or file. `ImageIndex` is a
  type alias and `ImageEntry` moved to module level.

## Exclusions and unavailable evidence

- No build was run for this review. Every result above is from source reading
  and the custody logs.
- The rpptx, rpptx-render, rpptx-cli and rdocx-cli test binaries and Python and
  WASM consumers were not run in custody. They are final-union debt per
  `F-X306-design.md:258`.
- The pre-existing stale owned-replace cache (custody `logs/022`, routed to
  F-X323) is outside this diff.
