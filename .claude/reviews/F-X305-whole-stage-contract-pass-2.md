# F-X305 whole-stage source contract review, affected pass2

Independent reviewer: cell_picture_review. Successor author: s96_parallel_readiness. This audits only D305-W1's actual callable/loan successor. It is not a repeated whole-stage implementation review, an author self-review, design approval or an execution qualification. No candidate, product, canonical file or runtime changed.

## Verdict

Zero defects, zero smells, zero nits in the affected successor. D305-W1 is closed as a source contract. The exact real `prepare_font(&FontData,&mut FontUsage)` and disjoint pair-scoped usage loans are now explicit. Actual typechecking/Send bounds, thread creation/refusal, panic/error outcomes and complete stage/runtime/final evidence remain unperformed.

## Exact input custody

Packet: `/private/tmp/s961-f305-whole-stage-contract-2`.

- MANIFEST.json SHA256 `ff6d482ae6e6f4ef303dbe5fdb5ec573d72d2ffd459c009b058c41901daf66f4`, four members, all actual lengths/hashes matched.
- REPORT.md SHA256 `6ef9982303a4e13386bee5f071db628b0c2643624400e0750db8f16d8b8cf991`,20124bytes.
- DELTA.patch SHA256 `8ac7454ff71928b3f19617cd886a4f649fed5860bd8d405f5423e0193a44c1a6`,8567bytes.
- SOURCE_PINS.json SHA256 `9575f3c0e46f4b8646eba6eece388fb89c2b3008caa2713a23dde872575167d3`,28 actual pins matched. All original24 source/input records are byte-exact to Source1, four added records retain the original report/pins/manifest and actual pass1 review.
- Original actual review1 remains SHA256 `622b767afad08dc5577382ab9e3455982e7110dc14eb6af20d2ce800a6604327`, with its historical1defect. No verdict was retroactively rewritten.

Independently compared the complete old/new report and required DELTA.patch to equal the actual unified diff. The changed text is introduction, common immutable-input exception, font stage row and exact two-paragraph per-font borrowing/creation-failure roster. Other stage/domain/frontier/resource/control/final text is unchanged. The actual owning source remains `crates/oxml-pdf/src/font.rs:403-427`. No shipping source was patched or compiled.

## D305-W1 affected closure

The former false shared-reference premise is removed at REPORT:13/:25/:39. Actual font.rs415 iterates mutable BTree values, font.rs419 passes each actual loan, and font.rs427 requires `&mut FontUsage`. Source2 retains that signature. It names at most two distinct mutable VALUE loans obtained from the real ordered iterator, with one later reborrow moved into the scoped worker and the distinct earlier loan used on the caller. No usage clone, shared mutable reference, new Mutex, unsafe cast, alternate signature or Source/model mirror supplies authority.

REPORT:39 holds both original source and usage owners through the joined pair and prohibits advancing the iterator while those loans are in flight. The contract does not propose indexing the map twice mutably or reusing one value for both jobs. The original last-FontData lookup and actual preparation happen within their respective jobs. No missing-font error is selected eagerly before earlier preparation.

REPORT:41 makes the creation-failure path a real separate loan boundary: keep original references outside, form bounded reborrows for the scoped attempt, return a decline only when neither preparation ran, end the scope/captures, then call the same two ordinary jobs sequentially on the original distinct loans. It explicitly forbids recovering the consumed closure or reborrowing a still-live scoped loan inside the failure branch. This closes the missing concrete recovery path without duplicate preparation or an unsafe alias. Actual compiler verification is still required and is not implied by this source assessment.

On success the report requires actual captured outcomes and the owned join, ends the pair's loans, then performs the original earlier PreparedFont insertion before selecting/publishing the later outcome. Only afterward may the iterator advance. PreparedFont at actual font.rs33 is an owned result, and prepare_font427-476 returns owned subset/CMap/widths plus its existing cloned FontData/remapper, not a borrowed FontUsage result. Thus the proposed scope exit does not require an escaped usage loan. Original font.rs421 insertion remains part of the earlier outcome frontier, and later panic stays captured until that insertion succeeds.

The general earlier-error/consumer/panic rules at REPORT:15-19 remain unchanged. Both roles still use actual current FontData and separate FontUsage values. No result/error channel, ID/order, thread limit, fallback, existing request limit, feature recipe or public API is changed by the fix.

## Categories

- Correctness/contract: zero affected findings. Real callable and exclusive loan/capture/release/recovery boundaries are now named.
- Panic/error: zero affected findings. No missing-font/Option-to-PdfError lookup or insertion/consumer frontier was dropped. All actual fault controls remain due.
- OOXML/Source: zero affected findings. No parser, Field, source operation, layout or publication authority moved into this job.
- Lifetime/structure: zero affected findings. No new trait/generic scheduler/module/API, cloned usage, unsafe alias or shared mutation.
- Tests/evidence: zero affected findings. The original semantic-before-work and first-frontier controls remain unchanged and unexecuted. No fictitious build or RED/GREEN result.
- Smells: zero.
- Nits: zero.

## Preserved broader scope and limits

Pass1's no-additional-finding assessment for the other new stages is consumed only under the proven exact unchanged report/source scope. It is not new independent credit to the old batch draft or every hypothetical implementation. Root still must explicitly reconcile the selected whole-stage resource/source clauses into the single canonical F305 plan before approval and implementation.

Actual source/config/feature/target/artifact identity, callable type and Send verification, real font/page/image/raster activation, two-job/pending/drop controls, on/off full byte/error/held/public behavior, default-off/explicit opt-in/WASM routes, no-default, installed/CLI/concurrency/typing, schema/archive/Native/font/image corpus,49hashes/seven pixels, F286 mandatory/equivalence/omission/history/calibration and consolidated elapsed/RSS remain due. The selected bounded-concurrency/actual-workspace resource promise is preserved. No portable per-job heap ceiling, new cap, RSS waiver or standard distribution enablement follows.

This affected review ends at this report. No remediation or execution occurred. Root owns adoption, approval, source claim and every runtime lease.
