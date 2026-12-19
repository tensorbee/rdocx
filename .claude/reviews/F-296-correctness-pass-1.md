# F-296, correctness, pass 1

**Reviewed**: `work/f-296-codex` working diff against `788252e76e690c4063297794a15c38bbfe280ff3`. Thirteen files, 731 insertions and 5 deletions, SHA-256 `c71d049de85bdccc90a57c82fbb5fefe6b06b1092ebe2da94f73cf49e7ec436c`.
**Reviewer**: Codex, independent review agent.
**Verdict**: FAIL for the ordinary scoped criteria. Two defects, zero smells, zero nitpicks. A296-3 was excluded by the user's approved scope and skipped.

## Defects

### D1, collaboration metadata overwrites unrelated imported core-property XML

`crates/rdocx/src/document.rs:74800`, `crates/rdocx/src/document.rs:74819`, `crates/rdocx/src/document.rs:50965`, `crates/oxml-core/src/core_properties.rs:57`, `.claude/plans/F-296-design.md:19`.

The context method clones the typed core-properties model and replaces the whole physical part when known values change. The typed parser both omits raw values it does not model and reads recognized fields by local name without requiring the qualified core-property namespace. That contradicts the new operation's selective metadata contract.

With exact installed wheel `2b5d95bd1bb990a1d4c3011c39387a94725ec2544791412ca70f221f06b155dd`, I opened a package containing an imported `cp:contentType` value, a raw XML comment, and a foreign `alias:creator` in the core properties part. All three tokens survived ordinary save byte for byte. `set_collaboration_metadata` removed all three and emitted the foreign author's text as a genuine `dc:creator` instead of filling the absent qualified creator with the supplied identity. Prove which existing qualified fields own the update, and preserve unrelated physical XML through publication. This is a requirement for the new API. The existing complete replacement method has its own established contract.

### D2, context-authored comment extensions use another UTC spelling

`crates/rdocx/src/revision.rs:10743`, `crates/rdocx/src/comments.rs:3423`, `crates/rdocx/src/document.rs:74742`, `crates/rdocx-py/src/document.rs:20291`, `.claude/plans/F-296-design.md:33`.

The opt-in context pads precision to its selected canonical form. The explicit comment publisher reparses the context value when it emits `dateUtc` and uses the older trimmed format. The exact wheel wrote the context timestamp `2025-12-31T23:30:00.123400Z` into both core date values and both primary comment date values, while both root and reply `dateUtc` attributes were `2025-12-31T23:30:00.1234Z`. Both spellings preserve the instant. The approved behavior calls for one canonical representation for context-authored UTC outputs while retaining legacy explicit-date and undated behavior. Existing millisecond examples without removable trailing zeros do not distinguish these paths.

## Verification and pending gates

- The public Rust and Python context, optional initials and both checked comment entry points use the existing writers. Comparison keeps the existing options and diagnostic shape, and existing tracked authoring uses the explicit accessors. Independent installed controls also preserved author whitespace, XML punctuation and exact supplied author across core metadata, comparison and tracked revisions. The independent 140-case calendar probe agreed with Python UTC arithmetic across leap and non-leap centuries, positive and negative fractional-hour offsets and dates near the supported year bounds. `crates/rdocx/src/document.rs:13839`, `crates/rdocx/src/document.rs:74742`, `crates/rdocx-py/src/document.rs:921`.
- Exact Base Rust and installed Python semantic RED, separate fractional regression RED and the candidate GREEN receipts are retained. Five exact Rust checks passed, including the two ordinary F-296 cases and three adjacent compatibility controls. The locale rerun passed. Two installed story checks, seven installed compatibility checks, strict typing and both affected crates' strict Clippy passed. UTC/C and Pacific/Auckland/fr_FR.UTF-8 processes agree on field result `2025-12-31` and package SHA-256 `2e45990489679f4f5363b20c9eaf7ba63b660f9039eab1d59b74fecfe06583ce`. `/private/tmp/rdocx-s99-f296/final-rust.log:9`, `/private/tmp/rdocx-s99-f296/final-determinism-compare.log:1`, `/private/tmp/rdocx-s99-f296/final-installed-sha.log:1`.
- The approved integration obligations for the ordinary cases remain pending. The diff matched the frozen patch and passed `git diff --check`. The independent probes ran in memory with no fixture files left behind. No additional finding in the reviewed scope. `.claude/plans/F-296-design.md:67`, `.claude/plans/F-296-design.md:99`.
