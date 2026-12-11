# F-X287 note custody, microscope pass 3

**Reviewed**: Immutable successor v6 implementation against actual post-format v5, approved C1 and the retained pass 1, pass 2 and v6 proposal findings. Four affected paths, 282 insertions and 67 deletions. This is implementation review, separate from the ended proposal reviews.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in the affected source. This verdict does not assert a passing local gate or final acceptance.

## Scope and authentication

The freeze root is `/private/tmp/rdocx-s961-f287-implementation-1/native-green-frozen-6`. Its manifest hashes to `d970157a064cf64e3e4af5f53165e0764e51b1b2eba0dfe28df1794d79f58e44`. All 246 members authenticate. All 240 input entries match their frozen source copies and the manifest source map. The approved plan remains `d87375777af4e0635b24bd8112407195c2181398eb9d5b533ddbf03b5998592b`, including unchanged original 45A/14G and C1.

The report, inputs and actual-v5 correction hashes match the supplied `26d32c4c445f756ac56d3c07858bd3554494501a8d3822689dd152391c79de48`, `94e5e287504b64e5decfa85d55e40aa17a6776f914fc98ba7dee1c2740ff8f44` and `6e5d50623b790a1e78c9e7e31462a3d151ea7ec345d93c89c5ff7e12e1803433`. Independently comparing all 240 source copies with actual v5 post-format copies confirms exactly comparison.rs, integration_test.rs, HLD03 and HLD12 changed. Other 236 inputs are exact. All declared fixed external input hashes also match, including actual native A and retained failed receipts.

In the citations below, `S` means the exact freeze root above followed by `/source`. Frozen comparison.rs hashes to `68512995defcc5b17ea0033d2217571e0cbc43e5448004842371aefad142c8e7`, and integration_test.rs to `0cf67a1afc044e26b615fc489285f6e600b5dfabbe2526751eb0c9afeb353f26`.

## Defects

None in this affected source review. D5's former whole-inherited-scope comparison and the proposal's unknown bare-prefix-list omission are corrected in this snapshot. Prior findings and failures remain historical evidence, not rewritten as passes.

## Smells

None.

## Nitpicks

None.

## Required aspects

**Correctness, 0 findings.** `S/crates/rdocx/src/comparison.rs:6301` collects dependencies from both actual endpoint elements. `same_root_note_metadata` at6361 first requires the qualified root role, complete persisted identity and exact own endpoint bytes. Dependency comparison then retains effective name/value bindings rather than every unused inherited binding. Paragraph ownerNone matching, actual relocation closure and collision allocation stay on their existing paths. Source ordering and the prior endpoint, uniqueness, full staged reference and unselected-unit guards are unchanged outside the reviewed correction.

**Contract, 0 findings.** The property component at `S/crates/rdocx/src/comparison.rs:22778` extracts only self-closing Marker revisions with no content paragraph or nested revisions from the existing temporary paragraph-property clones. Its production inputs are fresh source parses. The actual property parser calls `CT_Revision::from_raw` at `S/crates/rdocx-oxml/src/run_properties.rs:1291`. That constructor at `S/crates/rdocx-oxml/src/revision.rs:447` and its Empty branch at560 fix pending flags false and read context absent. Existing equality at373 retains raw identity, author/date/kind/id and complete namespace-entry values and multiplicity. This reasoning does not extend equality to arbitrary revision or private Field state.

The residual properties keep their existing Debug representation. Original paragraph and marker occurrence ordinals preserve duplicates and interleaving. `GuardItem` equality at `S/crates/rdocx/src/comparison.rs:8886` adds the component without removing other existing comparisons. Separate Field observations and origin checks remain at7534 and7811. Its sole production construction at9390, recursive host bodies and Field transport preserve the component. Alignment call sites at9579 and9587 retain String signatures and original granularity. The concrete projection role at9714 keeps Source snapshots before signature-only scalar option selection. The empty-property-source suffix receives an empty component. No public API, model equality, Source budget or ownership authority is broadened.

**Panics, 0 findings.** The new endpoint slice follows an exact start/end match against the freshly parsed actual source tree. Missing identity, opening, UTF-8 or attribute decoding returns an error. The fixed two-endpoint arrays are zipped directly. Property iteration retains owned cloned records without new untrusted indexing or numeric conversion. Existing private marker construction remains the authority for these spans.

**OOXML, 0 findings.** The dependency collector at `S/crates/rdocx/src/comparison.rs:6334` uses actual endpoint-local scope and XML-decoded attribute values. Known qualified Word id/name stay scalar. Unknown bare NCNames record both possible prefix and default dependencies, including explicit bound/unbound state. The source ranges cover non-ASCII XML NCName starts and continuations, including supplementary-plane names and combining continuation characters. A qualified wildcard token such as `q:*` retains q. Escaped names are tokenized after the existing XML decoder, rather than from entity spelling. These are source observations, not executed Unicode/entity controls. Local shadowing is supplied by actual `XmlTree::source_scope`, not guessed from a canonical prefix. Endpoint bytes, QName/attribute namespace meanings, real relocation closure, schema order and opaque payload remain separate.

**Tests, 0 findings.** The new source-derived property control at `S/crates/rdocx/src/comparison.rs:25115` first checks identical raw markers, equal complete namespace contexts and a real Debug ordering difference. It challenges changed namespace values, duplicate markers, author/id changes and nonempty private residuals, plus public immediate-input refusal. The root identity control at25177 independently challenges unused declarations, used attribute and opaque QName bindings, unknown bare prefix lists, bound/unbound state, default dependency and local shadowing. It calls the actual predicate, preventing a later refusal from masking dependency loss.

The corrected two-lost fixture at `S/crates/rdocx/tests/integration_test.rs:41942` uses two real row containers and keeps nine total/eight selected revisions, actual tokens/owners/N pairs and the existing survivor interval. It avoids the unsupported trailing-paragraph merge premise while retaining discovery-order, exact old-pair, placement, reopen and final note-order assertions. Actual admission and those assertions are still execution debt at this review cutoff. The supplied cohort has 38 unique integration names and six unique lib names, including the previously unrun publication transport and affected projection/error controls.

**Structure, 0 findings.** The private two-role projection enum has the existing alignment and postcondition consumers. The occurrence component stays inside comparison guards. No new module, public API, trait, generic, persistent cache or alternate note authority is introduced. HLD03 and HLD12 describe the finite domain and leave the native/public/final obligations pending.

## Formatting applicability and evidence cutoff

Root's separately executed authorized formatter changed only comparison.rs and integration_test.rs. `native-green-6/FORMATTED_SOURCE.json` hashes to `5f52ae8d91ad657dce532dd3b31ba4fca863d4bf07d8c338d03f562007d331d8`. All 240 post-format source copies authenticate. I inspected the complete bounded formatting diff. It changes layout, trailing punctuation in Rust argument lists and equivalent closure blocks, with no source-policy or assertion change. This source assessment therefore also applies to post-format comparison `eff8eb4f75a88e1ceca0700a3d5fe1209cff4b30f8473a955029cc9480e3caad` and integration `29bad3748e2c2300cd5c824b789e1e6123f03cf690a8c14cc39ea78faf2d7ec8`.

At the actual receipt cutoff, `native-green-6/RESULTS.json` SHA `d2ad098e8e595533e4bced2b3b7427175966281566bba7807c099743a91e975a` contains rustc-version0, cargo-version0, owner-format0 and read-only format-check0 with applicable guards true. Early typecheck was active. There is no v6 producer, test, affected-check or Clippy result in that receipt. I ran no compiler, test, product import, generator, extraction or oracle. The v5 diagnostic101 and actual 35 PASS/3 FAIL remain failed evidence. This source verdict cannot substitute for v6 execution.

Original 45A/14G, the narrow legacy destructive-refusal disposition, Q28, actual new-output two-family Word saves/reopens, maximum37 names, SDK3.0.1 Office2019/2021 all-errors qualification, current installed Native/Python/CLI artifacts, typing, packaging, WASM, hash and full integrated acceptance remain required. No feature status, completion counter or acceptance ledger changed in this pass.
