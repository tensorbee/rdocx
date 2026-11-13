# F-X298, rdocx-oxml README body example repair, pass 1

**Reviewed**: commits `47155e419a190274254a5426af7fc5217dd34270` and `ba3eac8c7dea0b22c0e4cd38af12b68cc3eadef0` on `work/f-x298-readme-claude`, worktree `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x298-readme-claude`, parent `2fa1bdd6132a1b441bf2711bdffa0dd8acc19c86`. Two files, `crates/rdocx-oxml/README.md` +3 -1 and `docs/hld/10-bindings-spec.md` +1 -1. My own `git diff 2fa1bdd6 ba3eac8c` hashes to `abc346111eeb692c377703919d9295fded51f6cbf2b46abe41c9f37492a86ed1`, equal to `f-x298-readme-combined.diff` and its `.sha256`. `git diff 2fa1bdd6 47155e41` hashes to `e1a582df…67d2`, equal to `f-x298-readme.diff.sha256` and RUNS.json. The worktree is clean at `ba3eac8c`. The four log hashes in RUNS.json match the files. I built only in a `git archive ba3eac8c` export, see Check 2.
**Verdict**: 0 defects, 0 smells, 3 nitpicks

## Contract read

- `.claude/plans/F-X298-design.md:176-184`, the selected Q07 migration. `CT_Body.content` becomes `Vec<Arc<BodyContent>>` with variants and boxed payloads unchanged. Owned removals stay owned, and fragment-owned vectors "remain owned at that boundary and wrap explicitly when installed". No generic BodyContent wrapper is introduced.
- `.claude/plans/F-X298-design.md:196-203`. Both hidden measurement entrypoints, `Engine::measure_content` and `measure_content_deterministic`, take the actual `&Arc<BodyContent>` slot reference.
- `docs/sprints/CURRENT_SPRINT.md:327-329` at `2fa1bdd6`, the routing record. The README example no longer compiles, the other 20 cases do, and the repair is an F-X298 documentation fix with independent review, landing before the F-X321 claim. No product source changes.

## Check 1, the README example

- Before, line 42 pushed `BodyContent::Paragraph(Box::new(paragraph))` into `document.body.content`. After, it pushes `Arc::new(BodyContent::Paragraph(Box::new(paragraph)))`, with `use std::sync::Arc;` added above the crate import and a blank line separating std from crate imports.
- The `assert_eq!(document.body.paragraphs().count(), 1);` line is byte identical. The fence stays `rust,no_run`, one Rust fence, as `README_CASES` expects.
- **Arc::new against add_paragraph.** `CT_Body::add_paragraph` (`crates/rdocx-oxml/src/document.rs:13594`) would compile, but it would drop the only use of `BodyContent`, so the import would become unused and `-Dwarnings` in `compile_readme` would fail unless the import changed too. It would also stop teaching the low-level vector, which is the point of a README for a crate that "already owns the XML model". The design's wording for owned values installed into the shared vector is an explicit wrap, and `add_paragraph` itself is exactly `self.content.push(Arc::new(BodyContent::Paragraph(Box::new(p))))`. So the example now shows the same operation the helper performs. The compiler's suggested `.into()` would also compile but hides the representation the contract asks callers to see. `Arc::new` is the right choice.
- `rdocx_oxml` re-exports `BodyContent` at `crates/rdocx-oxml/src/lib.rs:39`, and `lib.rs:1` includes this README as the crate docs, so the example is also the crate's only doctest.

## Check 2, RED and GREEN, rerun

The writer's logs show what is claimed. `red-rdocx-oxml-readme.log` has `error[E0308]: mismatched types` at `README.md:42:28`, expected `Arc<BodyContent>`, found `BodyContent`, and exit 1. `green-rdocx-oxml-readme.log` has `compile ... ok`, `1 Rust examples compiled` and exit 0. `green-all-readme-cases.log` ends `CASES 21 passed 21`, exit 0, with 21 `Rust examples compiled` lines summing to 26 fences.

My own rerun. `build_rlibs` runs `cargo build --locked -p <package>` with `cwd=REPO_ROOT`, and `REPO_ROOT` is the parent of the script's own directory. No `.cargo/config` and no `CARGO_TARGET_DIR` exist in the tree or my environment, so the target is `<REPO_ROOT>/target`. I exported `git archive ba3eac8c` to `/private/tmp/s961-f298rev-export` and imported `readme_doctests` from that export's `scripts/`, so `REPO_ROOT` printed as the export and the only target used was the export's own `target/`. The environment was `env -u CARGO_TARGET_DIR`, PATH led by `/Users/atulsharma/.rustup/toolchains/1.97.1-aarch64-apple-darwin/bin` (`which` resolved cargo and rustdoc there, cargo 1.97.1 c980f4866, rustdoc 1.97.1 8bab26f4f), `CARGO_NET_OFFLINE=true`, and the script's own `--locked`.

- GREEN at `ba3eac8c`, `compile_readme` on the rdocx-oxml case. `compile ... ok`, `1 Rust examples compiled from /private/tmp/s961-f298rev-export/crates/rdocx-oxml/README.md`, exit 0.
- RED with only the README replaced by its `2fa1bdd6` blob. The same E0308 at `README.md:42:28`, exit 1. The README was then restored from the `ba3eac8c` blob and `cmp` confirmed it.
- Second route. `cargo test -p rdocx-oxml --doc --locked --offline` in the export ran `crates/rdocx-oxml/src/../README.md - (line 36) - compile ... ok`, 1 passed, exit 0.
- `rm -r /private/tmp/s961-f298rev-export` followed by `ls -d` reported "No such file or directory". The worker's `target/` was never used.

## Check 3, the HLD 10 signature and the scan for others

- `docs/hld/10-bindings-spec.md:3651` now reads `measure_content(&mut self, &LayoutInput, &Arc<BodyContent>, f64, Option<&str>) -> Result<(f64, Vec<Diagnostic>)>`. The source at `crates/rdocx-layout/src/engine.rs:4655-4661` is `&mut self, input: &LayoutInput, content: &std::sync::Arc<BodyContent>, available_width: f64, related_story_scope: Option<&str>` returning `Result<(f64, Vec<Diagnostic>)>`. It matches. `lib.rs:734` `measure_content_deterministic` takes the same `&std::sync::Arc<BodyContent>`, as HLD 10 line 4860-4861 already says.
- `git blame` at `2fa1bdd6` puts line 3651 in `78a3c9dc` (F-X290, 2026-11-10), before the F-X298 source change `b6cb26d0` (2026-11-12). So the stale line is a pre-F-X298 signature F-X298 should have updated, and the F-X298 attribution is right.
- My scan of `docs/hld/` for `BodyContent` finds four lines, `03-architecture.md:76` and `10-bindings-spec.md:3651, 4858, 4861`. All now say `Arc<BodyContent>`. A wider scan for `measure_content`, `body_children`, `body.content`, `content.push`, `CT_Body {`, `&[BodyContent]`, `Vec<BodyContent>` and the slot iterators finds only text that matches the source. `CT_Body::get`, `get_mut` and `remove` still return `&BodyContent`, `&mut BodyContent` and owned `BodyContent` (`document.rs:13680-13695`), `paragraph_slots` and `table_slots` exist at `document.rs:13450` and `13567`, and `Document::body_children` returns `&[Arc<BodyContent>]` at `crates/rdocx/src/document.rs:39000`, as HLD 03 and 10 state.
- Across every `README.md`, the rdocx-py and rdocx-wasm docs and stubs, and `docs/` outside `sprints/`, `BodyContent` appears only in the repaired README. `CHANGELOG.md:229` names `BodyContent` in the historical v0.16.3 compatibility note, which correctly stays as written.
- The writer missed nothing.

## Check 4, the full gate inventory failure

- `green-full-readme-gate.log` stops in `validate_inventory` with 18 `archive measurement differs` lines and compiles no README case. The recorded tuples are the `ARCHIVE_MEASUREMENTS` table, which the routing assigns to the F-X321 re-record.
- I ran `validate_inventory` from the export twice, once at `ba3eac8c` and once with only the README swapped to its `2fa1bdd6` blob. The two outputs differ in exactly one line, rdocx-oxml, observed uncompressed members 6298052 to 6298083 (+31 bytes, the 21-byte import plus the 10-byte `Arc::new(` and `)`) and compressed 1029305 to 1029315. Every other package line is identical. The rdocx-oxml gap from its record is about 120,000 bytes either way, so the failure exists at the parent and this diff does not cause it. `docs/hld/` is in no package archive.
- My export shows 22 failing packages and every member count one lower than the worker's. That is the missing `.cargo_vcs_info.json` in a non-git export, not a content difference, so I compared base against head rather than against the writer's absolute numbers.
- Ordering consequence. Archive members are compared exactly, so the README's +31 bytes must be in the tree the F-X321 re-record measures. The routing already lands this repair before the F-X321 claim, which satisfies that.

## Check 5, the commit messages

- Subjects `F-X298, migrate the rdocx-oxml README body example to shared content` and `F-X298, align the HLD 10 body content signatures with shared content`, both `F-XXX, short title`.
- Each body is one paragraph, and each ends with a `Tests, …` and a `Harness, …` trailer, as `.claude/WORKFLOW.md:449-458` sets.
- No `Co-Authored-By` or other attribution line. Zero em-dash, en-dash or semicolon characters in either message.
- `python3 scripts/prose_check.py --commit-msg` in the canonical repo reports 0 violations on each message as extracted from the commit. The custody copies `commit-message.txt` and `commit2-message.txt` equal those messages apart from git's trailing newline. `prose_check.py` on the two changed files also reports 0 violations.
- Factual claims hold. The E0308 text, the 21 cases, the 18 packages, the engine.rs line number and the statement that no other README or doc example pushes into `CT_Body.content` are all confirmed above.

## Defects

None.

## Smells

None.

## Nitpicks

- `47155e41`, the `Tests,` trailer says "README gate RED before and GREEN after". The full `readme_doctests.py` gate stays red after the change, as the body says. GREEN is the per-case `compile_readme` run. "README case" instead of "README gate" would keep the trailer true on its own.
- `ba3eac8c`, the subject says "signatures", plural, but the commit changes one signature. The body is accurate.
- `RUNS.json` names `47155e41` in its top-level `commit` field and the head `ba3eac8c` only in `head` and `commits`. Nothing rests on it, but a reader of the top fields alone sees the first commit as the subject.

## Not found

- correctness: no finding. The example compiles through both the README gate route and the crate doctest route, RED reproduces at the parent, and the assertion is unchanged.
- contract: no finding. The explicit `Arc::new` wrap is the installation form the F-X298 design names, and the HLD line now matches the source.
- panics: not applicable, documentation only.
- ooxml: not applicable.
- tests: no finding. RED, GREEN, all 21 README cases and an independent rerun in a clean export.
- structure: no finding. No new file, module, helper or binary.
- process: the README is the rdocx-oxml crate doc through `include_str!`, so `cargo test -p rdocx-oxml --doc` or the full workspace test would have shown this at F-X298 completion. How it escaped belongs to the sprint review, not to this repair.
