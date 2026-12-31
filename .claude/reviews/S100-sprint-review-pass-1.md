# S100 sprint review, pass 1

**Reviewed**: `sprint/s100` ledger head `7f612954947530ea425deaed057afb480efa55c8` against merge base `635416f96b113d14b5f1bfe1c49acc247d3f4137`. The diff covers 135 files, 28,494 insertions and 3,031 deletions across `oxml-chart`, `oxml-drawing`, `oxml-layout`, `oxml-pdf`, `rdocx`, `rdocx-cli`, `rdocx-layout`, `rdocx-oxml`, `rdocx-py`, `rdocx-wasm`, `rpptx`, and `rpptx-oxml`.

**Implementer**: Codex sprint orchestrator and Codex feature workers.

**Reviewer**: Independent Codex reviewer.

**Verdict**: 0 blocking, 1 should-fix, 0 nice-to-have

## Blocking

None.

## Should-fix

### S1. Completed plans and live capability rows carry forward pending gate wording

`.claude/plans/F-302-design.md:263`, `.claude/plans/F-303-design.md:157`, `docs/hld/02-scope-and-non-goals.md:331`, `docs/hld/02-scope-and-non-goals.md:336`, and `docs/sprints/CURRENT_SPRINT.md:38`

The terminal Open questions sections describe the final integrated checks and combined Word oracle as pending. Both plans and the completion ledger mark their scope complete. The exact product receipts record the completed package and combined Word gates. The live DOCX-064 through DOCX-069 evidence cells also keep the final checks pending or delegated to the sprint gate. Those cells describe current capability coverage. Explicit local-provider checkpoint sections can retain their historical account. Update the terminal sections and current row evidence to the verified scope. In DOCX-064, preserve the approved authoring qualification and F-X595 placement boundary. This is one fix-now completion documentation issue. `target/s100-final-gates/b25ab5f4b57cc7731df1691e5758af00367a1da4/binding-parity.log:6` and `target/s100-final-gates/b25ab5f4b57cc7731df1691e5758af00367a1da4/word-oracle-replay.log:3`

## Nice-to-have

None.

## Milestone gate

The S100 Word layout gate states that “The combined drawing page matches the pinned Word oracle at the declared geometry and SSIM thresholds.” The exact product producer passed that declared comparison, and the integrated replay reproduced the observed PDF. The final installed Rust, Python, Node and Chrome runs agree on the composed fixture. The broader M24 closure remains scheduled for S101. `docs/hld/14-development-backlog.md:3274`, `docs/sprints/SPRINT_PLAN.md:4403`, `target/s100-f303-oracle/composed-explicit-axis-word-pass13-comparison.json`, and `target/s100-final-gates/b25ab5f4b57cc7731df1691e5758af00367a1da4/binding-parity.log:1`

| Story | Verified acceptance and boundary |
|---|---|
| F-297 | A1 and the approved Word matrix cover cropped, rotated page and paragraph placement, physical owners and authored flags. A2 through A4 and A-B1 have the checked refusal, opaque-effect retention, position-generation and installed package evidence. The product replay reproduced the pinned matrix and transformed-shadow PDF. F-X595 owns exact table-cell and overlap renderer parity under the approved scope decision. `.claude/plans/F-297-design.md:223`, `docs/hld/14-development-backlog.md:3227`, and `target/s100-word-reference/f297-final-anchor-matrix/product-receipt.json` |
| F-298 | A1 through A3 verify grouped drawing order, frames, connector site identity and refusal, and the rich header text story. The retained Word controls cover actual shape and text-box placement. A-B1 uses the installed checked insertion path and reopens physical owners. `.claude/reviews/F-298-word-drawings-pass-3.md:6`, `.claude/reviews/F-298-metadata-pass-2.md:6`, and `target/s100-word-reference/native-rich-header-textbox-receipt.json` |
| F-299 | A1 through A3 verify owner-local SVG and PNG alternatives, retained unknown siblings, and supported fallback behavior. A-B1 includes the installed owner and edit controls. The exact native receipt and integrated WPS and Word2018 controls cover modern selection, exclusive fallback under ambiguous choices, and retained physical source. `.claude/reviews/F-299-word-compatibility-pass-4.md:8`, `.claude/reviews/F-303-composed-layout-pass-10.md:9`, and `target/s100-word-reference/native-word-f299-exact-pass4-receipt.json` |
| F-300 | A1 through A4 verify owner-local relationship lookup, admitted story positions, atomic failure, and independent chart and workbook editing. The native reference placements, exact Word edit receipt and installed mode check support A-B1. The integrated PowerPoint reader regression independently exercises valid chart rich text and unrelated roots. `.claude/reviews/F-300-word-charts-pass-6.md:8`, `.claude/reviews/F-300-integration-gate-pass-1.md:24`, and `target/s100-word-reference/native-word-f300-pass6-receipt.json` |
| F-301 | A1 through A3 verify the typed Word data and cache lifecycle, retained opaque data, and refusal of invalid roles. A4 retains the legacy PowerPoint schema and exact remap, now with the released nominal definitions instantiating the shared schema. A-B1 has exact installed Word and browser evidence. `.claude/reviews/F-301-metadata-pass-1.md:24`, `.claude/reviews/F-301-semver-remediation-pass-2.md:9`, and `target/s100-word-reference/native-word-f301-pass3-receipt.json` |
| F-302 | A1 through A4 verify exact inert payload bytes, graph reachability after removal, and checked paragraph or block boundaries. The Office and installed browser replays show the physical owner and corresponding bytes for A-B1. The integrated suite retains the independent shared-icon and refusal outcomes. `.claude/reviews/F-302-metadata-pass-1.md:24` and `target/s100-word-reference/native-word-f302-pass5-receipt.json` |
| F-303 | A1 verifies source ownership, drawing stacking and the bounded Figure and artifact behavior. The nested image retains its wrapper and source description with the existing unset PDF structure ID in the authored route. A2 passes the actual combined Word geometry and raster comparison. A-B1 is bound to the final installed cross-language product fixture. `.claude/reviews/F-303-composed-layout-pass-8.md:11`, `.claude/reviews/F-303-composed-layout-pass-13.md:19`, and `target/s100-final-gates/b25ab5f4b57cc7731df1691e5758af00367a1da4/binding-parity.log:6` |
| F-X438 | A1 and A2 pass the packed RGB parity and invalid-input controls. Both pinned Poppler tests passed on the exact product source for A3. A4 has separately retained and independently reviewed private elapsed-time and allocation measurements for the two raster paths. `.claude/reviews/F-X438-raster-qualification-pass-1.md:8` and `target/s100-final-gates/b25ab5f4b57cc7731df1691e5758af00367a1da4/native-custody/f295-native-workspace/workspace.stdout:1266`, `target/s100-final-gates/b25ab5f4b57cc7731df1691e5758af00367a1da4/native-custody/f295-native-workspace/workspace.stdout:1301`, `target/s100-final-gates/b25ab5f4b57cc7731df1691e5758af00367a1da4/native-custody/f295-native-workspace/workspace.stdout:1371`, `target/s100-final-gates/b25ab5f4b57cc7731df1691e5758af00367a1da4/native-custody/f295-native-workspace/workspace.stdout:1375` |
| F-X593 | A6 verifies the badge and link selectors and the observed passing main push and later failed manual run. The integrated README and policy checks passed. `README.md:7`, `.claude/reviews/F-X593-readme-badge-pass-2.md:9`, and `target/s100-final-gates/b25ab5f4b57cc7731df1691e5758af00367a1da4/readme-host-outcomes.json` |

The accepted product producer is `b25ab5f4b57cc7731df1691e5758af00367a1da4`. Its native workspace, installed binding, package, static and deterministic hash checks passed. The host run recorded the complete platform evidence. The recorded full head `231c54bb55dbae9c8273d34018b97e3af6c303b1` added reviewed DOCX-070 metadata and the owner policy test. The full policy rerun passed, and its applicability receipt confirms the product evidence at the unchanged product scope. The subsequent ledger-only delta has its own passing checks. [Hosted CI run](https://github.com/tensorbee/rdocx/actions/runs/52883263405). `target/s100-final-gates/231c54bb55dbae9c8273d34018b97e3af6c303b1/full-evidence-applicability.json`, `target/s100-final-gates/231c54bb55dbae9c8273d34018b97e3af6c303b1/final-ledger-policy.log`, and `target/s100-final-gates/b25ab5f4b57cc7731df1691e5758af00367a1da4/hash.log`

The completion ledger documents nine delivered stories and the approved F-X594 carry. F-X595 is separately pending in S101 and owns the documented floating-picture remainder. DOCX-070 remains partial with that live owner. Internal benchmark measurements remain in the retained private evidence. `docs/sprints/SPRINT_TRACKER.md:132`, `docs/sprints/BACKLOG.md:1064`, `docs/sprints/BACKLOG.md:1065`, and `docs/hld/02-scope-and-non-goals.md:337`

## Not found

No additional sprint-level findings in interactions, duplicate schema ownership, crate layering, deterministic harness deltas, dependencies, or public surface. Shared SmartArt definitions preserve the released nominal PowerPoint types while the Word facade retains its lower-layer dependency direction. The new direct binding dependencies serve the typed drawing and JavaScript array surfaces. The PNG dependency serves the paired compatibility preview encoder. The package verifier validates the generated class inventory used by the installed consumers. The scoped compatibility reviews and integration checks cover the public struct shapes and effect ordering. `crates/oxml-drawing/src/diagram.rs:6`, `crates/rpptx-oxml/src/diagram.rs:5`, `crates/rdocx-wasm/Cargo.toml:27`, `crates/rdocx/src/document.rs:1432`, `scripts/sprint_workflow.py:4189`, `.claude/reviews/S100-oxml-layout-semver-remediation-pass-1.md:1`, and `.claude/reviews/S100-word-semver-remediation-pass-1.md:1`
