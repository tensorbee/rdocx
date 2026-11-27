# F-X389, working microscope, pass 1

Reviewed independently against the sole approved F-X389 design and its five HLD impacts. The reviewer authored no F389 implementation or test remediation. This pass changes only this report.

**Verdict: 2 local verification defects, 0 smells, 0 nitpicks.** No supported product correctness defect was found. The implementation cannot complete until Q1135 and Q1136 are repaired, affected checks pass and the next independent pass is clean. No remediation was performed here.

## Source and scope

Worker branch is `work/f-x389-codex`, Base `6f72c740ac5de9fa6714120cdcdc3d75c60e660f`. F389 remains in progress. Eight feature paths against Base total 25,434 added and 11,925 removed lines by Git numstat. This includes test formatting and provider composition, rather than that many new product statements. The paths are the sole plan, comparison.rs, revision.rs and HLD 03, 04, 10, 12 and 14.

The reviewed final baseline comparison SHA-256 is `3df49d5aa6056469a4df31231a31b2652baf458a6a9ab5c6f2bafb25d9f26756`. Its immutable image is `.claude/scratch/F-X389-Q1133-exact-error-source1-20261127/AFTER-comparison.rs`. Revision SHA-256 is `57bb9faaba800f79ce4d95b142545b693caac15b447c949747cd5beb2fee4bf2`, with immutable image `.claude/scratch/F-X389-Q1128-partial-predicates-source1-20261127/BEFORE-revision.rs`. Citations to comparison.rs and revision.rs below refer to these final baseline bytes. The formatted comparison production prefix is 1,136,456 bytes, SHA-256 `7c7c117a4e2c81bb43ca373f07773c330648981ba890c7f62fea9ebac5bf98ff`.

During the campaign, immutable images were used instead of temporarily mutated live files. After campaign END, the restored 35 source/configuration and 221 tracked Rust/build roles were independently checked against their recorded baseline. This report does not assess a temporary mutant as the implementation.

Provider provenance was separated through the HANDOVER-first post395 adoption and F398 union packets. F395 adoption retains its 23 Base-exact provider carriers and the eight dirty F389 paths. The F398 donor-to-final production comparison delta was inspected in full, along with the revision observer delta. Actual call sites carry the separate Whole-stage and terminal-parent operands. Neither a whole historical regression file nor an old HLD snapshot is authorized for wholesale integration. Later canonical registry additions must survive reconciliation.

## Defects

### D1, Q1135, test result tuple fails the required Clippy gate

`crates/rdocx/src/comparison.rs:44997`

The structural-custody helper closure spells a nested `Result<(usize, Vec<usize>, Option<usize>, Vec<usize>)>` result. Root's scoped Clippy child 16651 ended 101 with `type_complexity` at this expression and unchanged 35+221 guards. This is a supported local gate defect, with no product runtime failure inferred. Give this existing concrete test result a bounded readable representation while preserving its positions, optional selection and vectors. Do not suppress the lint or alter custody predicates.

### D2, Q1136, two singleton Range slices fail the required Clippy gate

`crates/rdocx/src/comparison.rs:49153`
`crates/rdocx/src/comparison.rs:49225`

The observer negatives pass singleton Range array expressions to the range-slice argument. The same scoped Clippy run reports `single_range_in_vec_init` at both. Preserve one Range per call and its exact start/end operands using a slice-preserving expression. The first control must still observe the actual deleted text leaf inside the selected terminal paragraph. The second must still supply the actual whole preceding run and require the qualified-leaf-owner error. Replacing either with an integer range collection would change the test's meaning. No product policy or runtime error is attributed to this lint.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Implementation assessment

Correctness and contract were traced through the actual body, control and cell publishers, rather than only the shared admission helper. At comparison.rs:25567 the final-pair witness requires a real final matched paragraph, changed signature/boundary, hyperlink gain or loss, actual source metadata and qualified physical coverage. It excludes unsupported raw, fields and controls and checks marker disjointness across containing-owner paragraphs. At comparison.rs:25980 the old and new paragraphs become distinct entries without complete-field credit. Existing whole-field behavior retains its own stage operand.

Body publication around comparison.rs:13037, cell alignment at comparison.rs:21541 and control publication around comparison.rs:22260 consume the witness with the correct original/edited source side. The cell path carries an actual optional witness and preserves the old provider None route. Root restoration at comparison.rs:25705 follows the final mark/property mutations. Its bounds and checked delta rebasing preserve retained leaf observations in the unchanged child tail. Hyperlink restoration at comparison.rs:25763 checks qualified relationship/anchor identity against the modeled side, preserves source opening/closing spelling and uses actual destination namespace authority around generated tracked children.

The selected old paragraph keeps the intended insertion/deletion paragraph-mark sequence, while the inserted final terminator remains retained. No global relaxation of paragraph comparison, source authority or field ownership was found. Drawing docPr normalization at comparison.rs:10236 and comparison.rs:26328 is confined to comparison identity. The strict source-content signature remains distinct.

The revision exception at revision.rs:3143 is limited to Accept with selected IDs, qualified terminal partners and real observations outside the pair. Body and grammar-proved block-control ancestry, mark state, gaps and trailing body sectPr are checked. Its use at revision.rs:3351 preserves existing same-cell behavior. Whole-run observations still fail existing text-leaf qualification at revision.rs:841. Reject, other scopes, in-chain observations and unsupported physical owners retain refusal controls.

Panics and structure were checked around the added slices, index selections, source extraction, reverse edits and leaf rebasing. No supported untrusted-input panic, unchecked new range assumption, public API expansion, speculative trait/generic or forwarding wrapper defect was found. The test-only complexity issue is D1. No independent OOXML defect was found in root/child order, QName/relationship scope, alias preservation, unmodeled raw exclusion or the unchanged provider paths.

## Acceptance and lifecycle coverage

The review inspected assertions and fixtures against A1 through A12, including the later approved amendments. Source coverage includes BASIC72 at comparison.rs:46656, ALIAS18 at comparison.rs:46851, complete-field carriage at comparison.rs:47113, formatting/whitespace at comparison.rs:47225 and owner-specific relationship graphs at comparison.rs:47327. The matrix distinguishes zero/one/many preceding paragraphs, gain/loss, body/cell/control, default and alternate segmentation, both literal destinations and actual subsequent comparisons.

Structural custody helpers and controls at comparison.rs:44976, comparison.rs:45341, comparison.rs:45618 and comparison.rs:45850 distinguish authored declarations from finite inherited closure. They retain exact other bytes and source/destination binding authority. Direct, nested and typed-cell coverage is at comparison.rs:46263. This is not generic XML normalization or permission to ignore a new frontier.

The residual groups at comparison.rs:47820, comparison.rs:47930, comparison.rs:48039, comparison.rs:48187 and comparison.rs:48297 retain material-ignore behavior, real note/comment owners, source errors, staged first-error competition, actual selectors, changed-held refusal, partial literal content/marks/kinds and repeat behavior. The marker and complex-field strict ledgers preserve earlier failures instead of stopping before later cases. Their previous failed epochs remain historical evidence, not passing results. Q1128 through Q1133 corrections were assessed through their actual source and subsequent source-bound native results.

Observer controls at comparison.rs:49040 retain positive outside-leaf publication and negative scope/owner/whole-run cases. BOX8 at comparison.rs:49552 uses actual VML/DML source observations, nonempty preceding maps, both saved destinations and a subsequent comparison. The M09 control at comparison.rs:48695 validates loaded and comparison-prepared physical/model premises and both plain full lifecycles before the raw negative. Its error atomicity checks precede exact direction-specific error assertions.

Recorded native evidence was consumed without executing tests in this review. The earlier alias, carrier and observer runs, residual epochs and corrected native16 evidence were inspected through HANDOVER-first packets, receipts, raw streams and source identity. These are local native Rust observations. They do not establish installed Python, Word or final integrated acceptance.

All five required HLD impacts describe current provider/consumer intent: HLD03 terminal/source ownership, HLD04 raw/namespace/relationship custody, HLD10 unchanged public contracts and literal destinations, HLD12 discriminating local/final evidence and HLD14 feature scope. Their incoming provider material remains applicable. This review does not authorize replacing newer canonical bookkeeping with worker snapshots.

## Independent actual mutation classification

The actual packet is `.claude/scratch/F-X389-mutant-rebind5-20261127/actual-campaign1/`, abbreviated R below. HANDOVER was read first. Manifest SHA-256 is `6238ffb7ef6993fc90f75edcbcb846a71428d0ec4daf8f1f20ac002465154081`, with 258 payloads. Independently checked payload hashes/sizes, all 28 started-and-waited child receipts, 56 raw streams, 56 variant PRE/POST 35+221 guard bundles and 14 restored baseline bundles. Cargo artifact records join actual library source/test-profile output and post-command artifact identity. No binary was executed by this reviewer.

The frozen protocol SHA-256 is `23a6e85663602ed6bd52d3556c7100b1bd5954f8679353a306968ac7fff6b0bb`. All fourteen original single-fault operators retain their original semantics. Every LIB child ended 0 and every deciding body ended 101. These exits alone are not kill proof. The table identifies the actual semantic frontier after inspecting each corresponding baseline fixture and raw failure.

| Variant | Actual raw citation | Independent deciding observation |
|---|---|---|
| M01 | R/M01/BODY.stderr:83 | Pairing the two terminal entries makes qualified positive comparison fail with missing terminal body output slot. |
| M02 | R/M02/BODY.stderr:417 | Marking the retained inserted terminator makes qualified positive comparison fail at adjacent-paragraph removal. |
| M03 | R/M03/BODY.stderr:491 | Dropping the old deletion mark changes qualified positive comparison to an acceptance body-item failure. |
| M04 | R/M04/BODY.stderr:397 | Excluding the zero-prefix terminal case makes the real sole-paragraph positive fail acceptance. |
| M05 | R/M05/BODY.stderr:1176 | Substituting main-part ownership loses the literal expected header hyperlink envelope in the actual owner lifecycle. |
| M06 | R/M06/BODY.stderr:9629 | Removing the real cell witness makes the qualified cell positive fail acceptance at body item 1. |
| M07 | R/M07/BODY.stderr:9221 | Using the opposite source side makes actual cell restoration fail hyperlink shell coverage. |
| M08 | R/M08/BODY.stderr:194 | Removing the Uncarried early decline changes the exact authoritative error from acceptance body item 0 to the later complete-source-carrier error. |
| M09 | R/M09/BODY.stderr:4341 and R/M09/BODY.stderr:5219 | With only the original raw-extra guard disabled, both raw gain/loss comparisons return Ok instead of baseline exact Err. |
| M10 | R/M10/BODY.stderr:445 | Clearing the actual preceding observation publication makes the qualified BOX positive fail acceptance. |
| M11 | R/M11/BODY.stderr:814 | Allowing Reject in the bounded observer exception returns Ok where the actual selected-ID Reject control requires Err. |
| M12 | R/M12/BODY.stderr:8229 | Omitting final postmark root restoration makes the qualified BOX positive fail acceptance. |
| M13 | R/M13/BODY.stderr:5885 | Dropping only terminal parent context makes the qualified BOX positive fail acceptance. |
| M14 | R/M14/BODY.stderr:2 | Removing comparison-only docPr normalization breaks equality for drawings differing only in docPr identity. |

All fourteen are meaningful semantic failures eligible for integrator credit. No compile, setup or protocol failure is credited. M08 proves the expressly specified first-error ordering discriminator. It does not prove admission of an unsafe Field, since an independent later guard still refuses. M09 reaches all sixteen loaded/prepared premises and both plain full lifecycles, then changes both raw Results from Err to Ok. The strict final ledger records four attempted, two completed and two failed cases. No second guard was dropped. Raw-negative atomicity after a successful mutant comparison is not claimed.

For M01 through M07, M10, M12 and M13, an earlier semantic refusal of an otherwise qualified baseline positive is itself the observed difference. Later assertions in those mutant bodies are not described as visited. The campaign's recorded zero automatic credit remains immutable. This table is the independent semantic classification, not a rewrite of its data.

## Remaining gates and handback

Q1135 and Q1136 require bounded test-only remediation and affected Clippy evidence before the next clean microscope. The actual mutation observations remain tied to the reviewed frozen baseline and must be reassessed for applicability after changes without inventing fresh execution.

Scoped verification, metadata/prose/adapters, structured preparation, provider checkpoint and integration remain owned by the normal workflow. Installed Python 3.9/3.12, CLI/stubs, WASM, Word 16.115, schema/native parity, unchanged 49 hash baselines, seven samples and the sprint's final integrated riders remain explicit debt. No final gate, completion or downstream F390 dependency release is claimed here.

END. Only this report was written. Review control and the worker report lease return to the integrator.
