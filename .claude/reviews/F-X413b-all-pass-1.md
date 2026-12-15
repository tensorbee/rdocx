# Microscope review: F-X413b (all lenses, pass 1)

**Feature**: F-X413b (Close all 15 penalized hostile-input cells on neurotic_docx_bench bombs_2612)
**Branch**: `work/f-x413b-gemini`
**Reviewer**: gemini
**Scope**: Working diff across `crates/oxml-opc/src/package.rs`, `crates/rdocx-layout/src/engine.rs`, `crates/rdocx/src/document.rs`, `crates/rdocx/src/lib.rs`, `crates/rdocx-cli/src/main.rs`, `crates/rdocx-cli/src/commands.rs`, tests and HLD updates (`04`, `08`, `12`)

## Summary

0 defects, 0 smells, 0 nitpicks.

## Findings by lens

### Correctness

0 findings. Overlapping ZIP entry data ranges (`Z1`) are refused before decompression via sorted `(data_start, data_start + compressed_size)` spans while keeping adjacent, zero-length and central-directory-overlap (`fx307_physical_audit_offset_and_range_controls`) contracts intact. `rdocx-cli` formats declared-size-lie errors (`Z2`) with explicit invalid-ZIP wording without altering the pinned F-X307 `oxml-opc` error string. `validate_section_page_geometry` refuses `S4` (`> 288,000` twips or `i32::MIN` margin) and `S5` (`<= 0` dimensions or non-positive printable area) across all render entrypoints while keeping omitted `w:pgSz` Letter defaults intact. `DocumentAdmissionLimits::CLI_DEFAULT` enforces archive and streaming pre-DOM XML admission caps in `rdocx-cli` with an explicit global `--unbounded` opt-out while keeping Rust library `Document::open` unbounded.

### OOXML and schema discipline

0 findings. All admission checks are read-only preflight passes that never rewrite or mutate imported package bytes. HLD files `04-opc-and-packaging.md`, `08-rendering-spec.md` and `12-testing-strategy.md` reflect the current contracts.

### Structure and boundaries

0 findings. No new crate, module, trait, feature flag or generic parameter was introduced. `oxml-opc` stays free of `rdocx-*` dependencies.

### Security and robustness

0 findings. All 15 previously penalized `bombs_2612` cells (`B1`, `B9`, `E1` to `E6`, `S2`, `S4`, `S5`, `S7`, `S9`, `Z1`, `Z2`) refuse explicitly (`R_EXPLICIT`) in `< 1.8s` even in unoptimized debug builds, while `C0`, `C1` and `X4c` succeed cleanly in `0.07s`.

### Tests and evidence

0 findings. All 110 `oxml-opc` unit tests (including `overlapping_zip_entries_are_refused_before_decompression` and every F-X307 test), all 3 new `rdocx` regression tests (`absurd_and_degenerate_page_geometry_refused_without_pdf_output`, `xml_admission_scan_refuses_element_paragraph_row_and_comment_ref_floods`, `xml_admission_scan_refuses_deep_field_nesting_and_absurd_grid_span`), and both new `rdocx-cli` integration tests (`cli_declared_size_lie_reports_named_invalid_zip_diagnostic`, `cli_package_read_limits_refuse_oversized_xml_part_early`) passed. `cargo clippy -p oxml-opc -p rdocx-layout -p rdocx -p rdocx-cli --all-targets --all-features -- -D warnings`, `cargo fmt --all --check` and `scripts/prose_check.py` all passed cleanly.

### Hygiene (disk and ad-hoc files)

0 findings. Worktree `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s962-f-x413b-gemini` uses shared `CARGO_TARGET_DIR` (`196M`, no local `target/`), zero untracked scratch files, and all temporary benchmark PDFs ran inside `tempfile.TemporaryDirectory()` and were removed immediately.
