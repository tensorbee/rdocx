# F-X340, design contract, pass 2

**Verdict**: 0 defects, 0 smells, 0 nitpicks.

**Reviewer**: Codex, independent agent `/root/contract_337`, on 2026-11-14. The reviewer did not write the revised draft or run the INT's regression campaign.

**Reviewed**: `.claude/plans/F-X340-design.md`, draft revision 2 with the completed regression comparison, SHA-256 `f483d92f23fd1c0cea16b00fa3373fb54de773c5ec15256bf10f20a411563609`. Read the story custody `HANDOVER.md`, revision 1 contract pass and rulings, revised prototype and helper consumers, discriminators and logs, and the new comparison receipt.

`C/` below means `~/rdocx-temp-custody-20261112/s961-f340-design-1/`. `R/` means `/private/tmp/s961-f340-codex-design/`. The retained evidence tree and target were read only. No Cargo command, source edit, profile change or external oracle run was needed for this pass.

## Prior findings

| Finding | Disposition |
|---|---|
| D1, bibliography offsets skipped the byte order mark | Closed. `SourceXml::parse` adds the source displacement to both reader positions and recognizes a declaration at that physical displacement. All consumers receive physical ranges, including source add, replacement, removal and bibliography style options. BS1 to BS4, BS6 and BS7 discriminate the correction, and N11 restores the bad offsets |
| D2, the original tests could not reject a prefix-only namespace rule | Closed. The probe and A15 include the foreign-name scan. FB1 to FB3, FR1, FW3 and default-namespace DB1/DB2 exercise actual bindings. N10 counts a prefix bound to the wrong namespace as held and is RED on the declared legs, including the known residual settings cases |
| S1, root binding confused with nested scope | Closed. The draft cites `ensure_fixed_word_prefix`, distinguishes the root from nested rebinding, reads the actual inner placement scope, and removes the false universal claim about `w` below the settings root |
| S2, superseded Base | Closed. The Base is 353320b4 plus F-X334 revision 3, with explicit source hashes and composition. Earlier observations remain attributed to their actual source |
| N1, diff count | Closed. The draft records 268 added and 43 removed for revision 2, and the corrected revision 1 count |
| N2, bracket citation convention | Closed. Citations explicitly refer to the re-pinned Base or prototype |
| N3, HLD citation | Closed. The mail-merge source metadata paragraph is identified at HLD 04 lines 737 to 744 |
| N4, missing merge-output consumers | Closed. Semver, consumer map and A10 name ordinary, section and rich mail-merge outputs, with MM1 as the concrete output leg |

The pass 1 settings-model finding is correctly retained under existing F-X347. FW2 and FV2 explicitly pin its remaining foreign names. F-X340 completion does not close that separate finding. The earlier bibliography byte-order-mark refusal was folded into this contract and is covered by D1's correction.

## Source and contract closure

Authenticated prototype files in the frozen export are:

| File | SHA-256 |
|---|---|
| `crates/rdocx/src/field.rs` | `693eef7d6ffbed72390347b099b6eeb3e580edeb45cb89e5ada965acc989d5e0` |
| `crates/rdocx/src/bibliography.rs` | `75a43100405ec404acdfd3fc896921c3d8b7809694c38f435cd1808f8aa4a05f` |
| `crates/rdocx/src/document.rs` | `dd964f21bcf573fe4112cd9a6ec288690939fa6a4f5316a61a53d446d7a53a4e` |

Source tracing covered `element_inner_scope`, `close_used_namespaces`, every `placed_merge_element` call, the existing-odso rebuild and synthetic-odso placement, recipient children, `place_source_xml` and all its callers, and the `SourceXml::parse` consumers.

The two shared namespace helpers have concrete callers and parameter contracts. The inner-scope helper includes the placed parent's own declarations, including empty elements, and compares the full namespace value rather than the prefix alone. The fragment helper closes only used bindings on each generated top-level element. The existing odso shell and retained producer bytes bypass generated-fragment closure. Contributor values use their role node's inner scope rather than the collection root's scope. No public signature or binding export is added.

The physical-offset correction is centralized in the existing source reader. Its declaration guard, node start/end ranges, empty-element test, content spans and subsequent splices all index the same original bytes. Mail-merge placement uses the already serialized settings bytes, while bibliography placement uses the now-physical source-node ranges. The BOM and foreign/default-scope acceptance rows are separate, observable contracts with reverting mutants.

The public entry points and affected consumers are complete for the bounded change: Native/Python mail-merge package authoring, authored recipient data copied into each merge-output family, Native source add/replacement, and all bibliography operations affected by physical ranges. No new general raw-XML validation or retained-producer rewrite is promised. Prefix aliases, default namespaces, nested foreign bindings, no-op and removal controls, reopened reads and producer re-update are explicitly covered. HLD and Semver statements agree with those boundaries.

## Authenticated regression completion

The reviewed receipt is `R/logs/REGRESSION-COMPARISON.json`. The reviewer independently recalculated its applicability and outcomes without rerunning the binaries:

- The frozen F-X334 prototype source manifest hashes to `870f7d0def6292e80922600d9dc1d9fca2d53253fe01fc0ae934854829d51eda`.
- All 358 listed source/configuration inputs were hashed against the frozen F-X340 export. Exactly `crates/rdocx/src/bibliography.rs` and `crates/rdocx/src/field.rs` differ, at the intended prototype identities above.
- Both actual regression logs match the receipt's SHA-256 values. Their independently parsed 2540 per-test outcome rows, including ignored reasons, are identical: 2533 passed, seven ignored, zero failed on each side.
- The prototype binary actually present in the frozen target hashes to `2b9d0a688073706a3de73370d57fb8f12a034ad221c682042380ee940092bdee`, matching the receipt and the log's selected artifact.
- Both selected Cargo test fingerprints have profile hash `6149052263147086101`, identical features `["default", "html-import", "render", "system-fonts"]` and empty rustflags. The unused DEV-profile environment difference does not identify the selected TEST artifact.

The Base producer is the independent F-X334 regression observation, with retained source closure and artifact record `4dd7344f`. Its mutable tree is not treated as the old source. The F-X340 run is INT-executed evidence, not a reviewer-run claim. Both are opt-level 1 semantic observations with debug assertions retained, not performance, native Office or final-union acceptance.

The earlier incomplete default-profile attempt remains partial. This report does not infer an aggregate result for it or replace it with the successful successor.

## Consumed focused evidence

The existing 40-leg probe, its every-part namespace assertions and its eleven mutant definitions were inspected against the revised acceptance matrix. In particular, N11 restores the displacement fault and differs exactly on the six BOM source mutation legs. N10 restores the prefix-only mistake and admits wrong-namespace generated names that the new foreign scan detects. Their custody logs remain designer-executed observations, not new reviewer executions.

The strip comparison records 477 equal parts, 16 settings parts differing only in namespace declaration placement, zero leaks, and six parts whose source mutation the Base refuses. The re-update evidence retains predecessor producer declarations while generated elements use the current scope. Those observations agree with the chosen preservation policy and the source call paths.

The prior whole lib and integration observations remain attributed evidence at their stated identities. The same two export-environment integration failures are not relabelled passes or waived for final acceptance. The completed regression comparison resolves the handover's named missing design item. No unaffected broad suite or oracle was repeated for this review.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Readiness and remaining gates

The contract has no unresolved finding from this pass. F-X334's approved provider contract is still required before F-X340 approval. Its completed independent pass 3 is not itself approval, and the INT must adopt its recorded wording corrections. Actual integrated provider completion and content re-pin still gate F-X340 claim and implementation.

The new committed regression discriminator, local RED/GREEN and applicable mutant evidence remain part of implementation. Existing whole-run observations are consumed only where applicable under the canonical workflow, with final integrated qualification retained. F-X347 owns the declared settings-model residuals. Python, CLI, native riders, the final hash harness and the full sprint gate remain pending. No baseline changed and no final acceptance is claimed.

This zero-finding contract pass ends here and returns control to the INT. No confirmation pass is needed.
