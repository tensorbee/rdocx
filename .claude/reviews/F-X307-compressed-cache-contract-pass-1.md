# F-X307 compressed-entry cache contract, pass 1

Preparation author: s96_parallel_readiness. Independent reviewer: cell_picture_review.

Reviewed the complete 107-line REPORT, HANDOFF, captured canonical draft and source/custody manifest at `/private/tmp/s961-f307-compressed-cache-contract-closure-1`. All four declared members and all 25 current source pins authenticated. Manifest SHA256 `b3a66455b6e806b0a3bdea5f55392796a1ac18c55857aa249851c95930bd3ad5`. REPORT SHA256 `3e61e95643c504f2c0613b666a76110164b3fccf8a7e19b6458a1787d8b1d082`. SOURCE_PINS SHA256 `37c37b1c999d75c4ef5676a4c01c70db41541c54746ae86ec004f2efbefe1d46`.

Verdict: 0 defects, 0 smells, 0 nitpicks in this finite candidate. No full F307 approval, production lease or byte/resource/runtime qualification follows. This review gives no new independent credit to the original batch draft authored by this reviewer.

## Defects

Zero.

## Smells

Zero.

## Nitpicks

Zero.

## Contract and source assessment

**Canonical stream proof:** candidate REPORT `:15` and `:40` to `:47` requires complete one-entry ZIP byte equality against the actual canonical writer, not just equal inflated content or CRC. This closes the stated cache-history-dependent stream counterexample for admitted entries. The old ordinary writer is the real start_file/write_all/finish sequence at `crates/oxml-opc/src/package.rs:303`. The optional proof genuinely recompresses current bytes once and may decline. It therefore does not claim zero-compression capture or a whole-call CPU saving. Root's selected canonical-proof direction needs to be reflected in the eventual canonical amendment, rather than treating the earlier draft's no-recompression capture wording as already implemented.

**Actual raw APIs:** the signatures are real at locked ZIP `src/read/zip_archive.rs:623` and `src/write.rs:1195`. raw_copy_file uses actual file options, comments and parsed extras at `write.rs:1114`, then copies the raw reader and finishes at `:1139`. It does not verify source CRC. The candidate's mandatory read-before-capture and separate current-byte proof supply the required different checks. No fabricated raw-compression writer or private dependency API is assumed.

**Mandatory reader and current bytes:** package.rs116-281 retains current entry/resource/name/decompression/CRC/metadata/XML order, including the final actual ContentTypes parse. The proposed optional work begins only after that full success. Candidate `cached_entry_matches` at REPORT `:51` compares the actual current serialized payload through ordinary decompression, then forces a nonempty-buffer EOF read. ZIP's Crc32Reader at locked `src/crc32.rs:71` and `:85` supports that explicit EOF requirement. Same name, size, Arc allocation, digest, model or prior expanded bytes cannot authorize a hit. Public Arc::get_mut behavior is preserved because no expanded owner or Weak is added.

**Metadata and offsets:** the current default options, timestamp feature split, platform system/external-attribute synthesis and regenerated flags are real at locked ZIP `src/write/options.rs:532`, `src/datetime.rs:186`, `src/types.rs:288` and `src/format/functions.rs:117`. The reader's options method at `src/read/zipfile.rs:343` creates actual comparable SimpleFileOptions, including system/external attributes. Candidate REPORT `:32` correctly distinguishes these filled fields from ordinary defaults. The 98-byte selected one-entry envelope is local30 plus central46 plus EOCD22, with names twice, no extras/comments/alignment/ZIP64. Global count/offset ZIP64 composition is explicitly pending, not presumed proved by a one-entry comparison.

**Generic versus concrete output:** candidate REPORT `:55` to `:61` keeps the public generic writer's actual I/O stages. Old payload write_all directly maps io::Error through `crates/oxml-opc/src/error.rs:10`, while ZIP raw_copy's io::copy error is returned as ZipError and maps through `error.rs:7`. The proposed additive concrete Cursor<Vec> API avoids pretending those channels are interchangeable for arbitrary custom writers. It preflights before creating the new ZIP, commits only a complete internal cursor to genuinely empty position0 output, and uses the original generic path for other buffers. The proposed API is explicit new Rust surface, not hidden specialization or a Python method. Any actual raw-copy failure after writing starts is propagated rather than retried in place.

**Real facade consumers:** fresh-buffer sites in REPORT `:67` to `:78` correspond to current package save/reread/encryption and Word/PPT byte/save/readback stages. Word to_bytes at document.rs28189 keeps staged_current_output, possible normalized reopen, actual work accounting and delayed receiver assignment. Word saves_as at28005 keeps first-before-second output and its independent debug reference. PPT to_bytes at lib.rs4284 keeps its save invariants, counter and saved_package. Other generic/fragment/embedded producers are expressly left unchanged. Same complete bytes are required across those paths under the common eventual Stored/Deflated policy.

**Retention and lifecycle:** the cache contains only names and Arc-owned compressed one-entry archives at REPORT `:26`, not older packages, source capabilities or expanded payload roots. The cap formula at `:84` to `:91` includes fixed Vec state, actual row/name/archive capacity and the separate Arc<Vec> allocation. Its 32 MiB is an explicit retained logical ceiling. It is not a bound on the two capture/canonical scratch buffers, inflate/parser state, allocator metadata or RSS. Those costs are disclosed as transient and remain actual final memory work. The fixed-capacity enrollment and per-package clone charge preserve the ceiling without claiming that Arc::clone makes metadata free. The exact target-qualified Arc charge is a declared remaining prerequisite, not a guessed header size.

Controlled mutation prunes only after its original mandatory operation at REPORT `:95`. Direct public edits can leave a bounded stale candidate but must pass full current-byte/options qualification before raw output. Clone carries complete mandatory fields in their old order and can decline optional retention. The Debug contract preserves the existing representation. New/fast reread has no cache chain and can conservatively drop optional candidates after its old success. These are coherent source contracts, with actual implementations, count hooks and held/drop observations still due.

**Controls and structure:** REPORT `:103` names genuine alternate-compressed-stream decline, CRC/size lies before optional capture, direct mutation, cache/clone histories, generic I/O classes, concrete atomicity and exact generic/concrete ZIP comparison. Successful semantics precede intended old recompression-work RED. Existing files and concrete dependency types suffice. No new trait, module, feature, expanded shadow, opaque writer specialization or Source shortcut is selected. No additional correctness, panic/arithmetic, XML/error-order, discriminator or structural finding was found in this bounded contract.

## Explicit residuals and pending evidence

The proposal does not close the stronger ORIGINAL physical local-header predicate through parsed extra getters. REPORT `:36` explicitly says they are insufficient. That residual must receive an actual physical-header predicate or an expressly reconciled contract before approval. The exact Stored media name/content-type table is also unselected at `:105`. Neither gap was misreported as implemented or fully closed, so they are not manufactured defects against this partial packet. The optional new buffer API and clone/Debug behavior, target-specific charge and global ZIP64 composition remain subject to actual adoption/implementation review as stated at `:107`.

The new production retention still requires the precise F286 optional-endpoint/census/constructor/absence/lifecycle composition before implementation. Existing 25 Native modes, complete 31-field registry comparison with 30 mandatory fields, original LocalCell302-byte and BindingPieces28-ID failures, held/history/calibration/RSS and budgets remain intact. A one-entry canonical comparison is not an actual Normal/omission pass.

All actual source implementation, producer/artifact/current-byte controls, first errors, generic/custom I/O, atomic save/encryption, installed/public/typing/schema/archive/WASM/package, unchanged 49 inflated hash keys and seven pixels, separately declared complete-ZIP delta and consolidated qualifying timing/memory evidence remain pending. No ZIP/parser/compressor, product import, fixture, compiler, test, controller, save, native action or measurement was executed. Only this private review file was written. Review pass ended.
