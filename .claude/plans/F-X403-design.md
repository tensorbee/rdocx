# F-X403, Correct the pending-note getter qualification oracle

**Status**: completed
**Sprint**: S96.1
**Size**: S
**Depends on**: none

## Problem

Q-S961-INT-1302 identifies a verification defect in the F392 current-consumer qualification. Its original carrier required inserted B note text from Document::footnotes before resolution. The getter actually joins direct lower paragraph runs. Normal2 exists, while its text remains inside a paragraph insertion and its pending direct-run projection is empty. This is not an established product defect or an absent note definition.

The independent getter review is `.claude/reviews/F-X392-pending-note-getter-contract-pass-1.md`, SHA808820e9f689efc1586e34b9db599727029959cae3e797e55c67a4e99ef64172. The already authorized correction and actual successful execution are evidence to adopt through this story, not work to conceal or relabel as a new execution.

## Spec reference

- `docs/hld/10-bindings-spec.md`, accepted-view paragraph contract at line156. This is a separate API from the note listing getter.
- `docs/hld/12-testing-strategy.md`, phase-specific lifecycle assertions and independent physical source custody.
- `crates/rdocx/src/document.rs:43227`, actual normal-note listing implementation.
- `crates/rdocx-oxml/src/text.rs:18988` and `:23756`, lower paragraph text and direct-run traversal.
- `crates/rdocx/tests/integration_test.rs:51561`, existing pending empty getter versus retained inserted B XML regression.

## Approach

Adopt only the existing two-site qualification correction under `.claude/scratch/F-X392-current-consumer-protocol2-20261128`. The pending normal2 expectation becomes empty text. The second change selects a fresh output directory so the failed first attempt remains immutable. No shipping source, existing product test, API, helper, module, fixture input or getter behavior changes.

Keep the complete corrected carrier and its before-image as qualification evidence with the original and corrected runtime records. Update the existing HLD12 testing intent to distinguish pending getter projection, physical retained text, and successful resolved destinations. Preserve reproducible source/configuration and input identities in durable custody before removing any temporary tree or target. This story does not introduce a second F392 plan, tracker, producer contract or new product test carrier.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Pending getter | Document::footnotes returns Vec<(i32, String)> | Normal-note IDs in file order, direct lower paragraph text, separators excluded | Actual opened Word pending package before any resolution |
| Retained physical source | Existing qualification XML graph assertions | Literal B text and qualified actual owner binding remain independent of getter text | Pending input and frozen raw XML |
| Successful resolution | Existing accept_all and reject_all calls | Each must return Ok4 on separate fresh documents | Resolution, public text/listing, save and reopen |
| Paragraph accepted view | Existing ParagraphRef::text | Separate accepted_text traversal, unchanged contract | No new claim from the note getter |

## Behavior contracts and evidence

| Surface | Exact behavior | Source | Discriminator |
|---|---|---|---|
| Pending normal notes | IDs1/2 remain, A text is exact, normal2 getter text is empty | Getter implementation and independent review | Existing failed and corrected carrier assertions |
| Pending B custody | Full literal B XML and its actual reference/definition association remain required | Frozen Word input980b3b69 and independent first-branch graph review | Unchanged selected raw XML and full input digest |
| Accept | Ok4, both notes with full text, zero revisions, exact destination graph | Corrected carrier and actual Native1 | Fresh document, save and public reopen |
| Reject | Ok4, only A and its definition/reference, zero revisions | Corrected carrier and actual Native1 | Separate fresh document, save and public reopen |
| Failure evidence | Original pending getter assertion101 is a verification failure | Original protocol1/NATIVE1 | Never claimed product RED or successful later operations |

No numeric, compatibility, error, ownership or XML publication behavior changes. No binding parity or general accepted-view getter promise is introduced.

## Dependency readiness

Formal dependencies are none. F392 stays draft and Q144 remains unresolved. This small oracle correction does not approve its comparison producer, qualify other Word outputs or unblock any F392 final acceptance. Before adopting execution evidence, compare its ten shipping/configuration pins and relevant caller/test predicates with the actual integrated source. Metadata-only ancestry can preserve applicability, while changed source requires a bounded affected assessment. Do not relabel an old execution as a run at a new SHA.

## Acceptance criteria

| ID | Input | Required observation | Local evidence | Final debt |
|---|---|---|---|---|
| A1 | Original and corrected carriers | Exactly pending normal2 text and fresh output path differ, inverse recovers original | CORRECTION.diff and APPLICABILITY.json | None beyond applicability |
| A2 | Immutable actual Word input | SHA980b3b69d94869e4d16a08b3560ab065477e8f837a86af5cf08d400ff813982b, IDs1/2 and full B source custody unchanged | Frozen input, graph24c14a and private raw XML | Other Word branches remain separate |
| A3 | Corrected complete Native body | Read/list completes, AcceptOk4 and RejectOk4, exact full destinations and both save/reopens | Protocol2/NATIVE1 actual build0/catalogue0/body0 | Final integrated qualification remains due |
| A4 | Failed original attempt | Actual build0/catalogue0/body101 and its unvisited frontier remain immutable | Protocol1/NATIVE1 | No product RED claim |
| A5 | Completion record | Independent microscope, bounded static/scoped applicability and durable custody | Existing story progress, source pins and real review | No F392 completion or broad oracle claim |

## Test matrix

| Case | Expected result | Wrong inference rejected |
|---|---|---|
| Pending B wholly inside paragraph insertion | Existing normal2 with empty direct getter and full retained B XML | Empty text means absent definition |
| Fresh Accept branch | Full B text and matching current reference remain after Ok4 and reopen | Pending getter expectation applies after acceptance |
| Fresh Reject branch | B definition/reference absent after Ok4 and reopen | Empty getter alone proves successful rejection |
| Original wrong pending oracle | Genuine failed assertion before list/resolution | Verification failure counted as product RED |
| Unexpected Err branch | Only actual unchanged-before/after observations could prove atomicity | Successful branches manufacture refusal coverage |

## Test plan

Registered test gate is regression. Consume actual source-applicable evidence instead of rebuilding solely for bookkeeping.

| Timing | Evidence | Required result |
|---|---|---|
| Retained OLD | Protocol1/NATIVE1 | Actual0/0/101 at wrong pending getter oracle, later stages unvisited |
| Retained corrected | Protocol2/NATIVE1 | Actual0/0/0, one passed footer, all original post-resolution guards reached |
| Local adoption | Exact carrier inverse, input/graph hashes, source/config pins | Changed oracle only, unchanged product and later assertions |
| Local scoped | HLD prose, adapters, diff, required status policy and independent microscope | Clean actual checks and honest evidence limits |
| Final union | F392 native/Word/schema/hash/full obligations | Remain pending at actual final source |

Corrected executable SHA f09a2082605b941db09a7f5226e0de3b32d6574b5fea9cadc8e98b3b605d5e31. Runtime manifest SHA66fcd636807cd2aed80f59405e9e22ce5b994c9c4ef3daab362c3bb62c57ba3a. The ten pinned source/config roles were rechecked after execution. The unexpected-Err atomicity branch was not executed. New Word outputs, genuine donor/reference-only swap, all held-object refusals and producer qualification are not supplied by this result.

## HLD impact

- `docs/hld/12-testing-strategy.md`: Phase-specific note getter, retained XML and resolved-destination oracle obligations.

## Risk routing

Verification-oracle and composition discipline apply. Preserve exact historical versus current source provenance, distinguish physical custody from public getter projection, and retain success/error frontiers. No shipping parser, serializer, rendering, dependency, binding or ownership change earns a new product rider. Existing F392 final riders remain due.

## Hash harness

Expected unchanged. No product or baseline edit. Final immutable hash harness is still due.

## Implementation checklist

- [x] Independent contract review and Root approval.
- [x] Verify exact source applicability, original and corrected evidence integrity.
- [x] Update only the HLD intent named above and existing progress/custody records.
- [x] Independent microscope and scoped checks.
- [x] Prepare a validated handoff without F392 acceptance or invented runtime claims.
- [ ] Root batch integration and final F392/full sprint acceptance remain pending.

## Open questions

| ID | Affected rows | Decision | Status |
|---|---|---|---|
| Q-S961-INT-1302 | F403 A1-A5, F392 pending getter observation | Adopt only empty pending normal2 oracle, preserve full physical source and successful destinations | Standing INT recommendation already adopted before protocol2 execution. Root approved on 2026-11-28 after clean independent contract pass2 SHA3fbf47ed22c776d80dada69662afde0ca9ea9e5d4581386e5f0ea554122132b2, under the standing INT recommendation ruling |

Contract closure: existing public calls and actual phases are concrete. The original four revision count, immutable Word input, literal graph and all post-resolution assertions remain unchanged. Independent contract passes confirmed that retained qualification evidence can support this oracle-only delivery without inventing a portable product fixture or pretending to rerun the body. Actual source applicability, durable custody, independent implementation microscope and scoped completion remain required.


## Prepared local evidence checkpoint, 2026-11-28

At immutable claimed Base8e7a14c567f8e7677a7be945b912ddc5d7df86ff, the implementation changes only the planned HLD12 testing paragraph. It distinguishes this inserted-note fixture from ordinary text insertion into an existing note. All29 original/corrected runtime members authenticate. The exact pending-getter/output-path inverse recovers the old carrier, Word980b and graph24c14a remain exact, and original body101 versus corrected body0 remain their actual separate epochs. Resolution markers are authenticated in stderr and the passing footer in stdout. No fresh product execution or product RED is claimed.

The current footnotes getter body is exact to executed83d source. Exact source exception diff8f0bf9fd binds F402's test-only correction and F341's unrelated template helpers/visibility/integration regression, without changing the selected consumer algorithms. No Rust/product/test/API or crate changes require another Clippy or Native run. Actual cargo fmt all check, tracked and affected prose,26 generated adapters and diff checks pass. The worker's rustfmt selection matches the pinned1.97.1 toolchain. Independent whole working microscope2bbbf38d reports0 defects,0 smells,0 nitpicks on the exact HLD and adopted evidence.

Source applicability and retained evidence are under F-X403-evidence/APPLICABILITY.json and SOURCE-EXCEPTIONS.diff. The original/corrected canonical packets remain immutable, and active F392 prototype source/target is not owned by this cleanup. Final F392 producer/native/Word/schema/installed/hash/full obligations remain pending. Status stays approved and shared execution stays in-progress. No final ledger, provider completion, push, tag or release is supplied.
