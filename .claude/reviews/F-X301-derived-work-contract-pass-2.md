# F-X301 affected PDF memo lifetime contract review, pass 2

Independent reviewer: s96_parallel_readiness. Successor author: cell_picture_review.

Verdict: 0 defects, 0 smells, 0 nits in the affected D301-DW1 correction. D301-DW1 is closed at source-contract level. The original pass1 report and finding remain historical. This is not compilation/runtime proof, whole-F301 approval or renewed review credit for D2/E1/E2/CRC.

## Scope and custody

Read the successor's complete affected D1 section, exact D1_ONLY.patch, APPLICABILITY.json and HANDOFF.md at /private/tmp/s961-f301-derived-work-contract-closure-2, then checked the actual unchanged callback/caller source. All five manifest members matched. Manifest SHA2560e526828f3b0eb3f5edd76d7edf4266554c9c0425d488162d61a301c26781de6, REPORT.md b9052b3cbe06bb56e30d32fbf3adf0ca20c7a69d00b97f6d9c31475a31b736b0, D1_ONLY.patch fbbd89a1e5688ed48c518c69f79d6ff86a301c9feee1559bb9f6d2e610f74b66. The retained patch exactly equals the recomputed full old/new report diff.

33 of34 current source pins matched. The sole drift is canonical .claude/plans/F-X301-design.md: captured055a00ea3dc9cd380863c774b62a4261df0dd606c5d72fa5829599c1e09a65b9 at24,652 bytes, current161209f54a18f6000474a5e40570d37f69381c8be91d486c4738bafdc57c8684 at26,474 bytes. Current plan appends the explicit Rust compatibility/release-version boundary. That current metadata was read separately and does not change the actual walk/image/writer source or the D1 owned-row proposal. Do not claim34 current-byte matches or rewrite the old pin. D2/E1/E2/CRC mechanism bodies and pre-D1 report prefix are independently confirmed byte-exact to pass1.

## Finding disposition

D301-DW1 CLOSED. Old ImageDecodeEntry<'a> retained callback-derived source/MIME loans. Successor REPORT.md:34-57 replaces those with owned Arc<[u8]> and String, and get_or_decode now accepts short method-call borrows. The unchanged public walk and recursive visit at crates/oxml-layout/src/output.rs:483-504 therefore need no lifetime extension. The actual writer callback at crates/oxml-pdf/src/writer.rs:527-552 can pass its current source/MIME to the method without allowing either callback reference to escape.

The source handle is cloned only after real decode success and optional enrollment preparations. MIME uses fallible try_reserve_exact plus push_str. Map/MIME reservation decline returns the actual successful decoded result, keeps an older positive row and introduces no input error or negative cache. Complete MIME/route/immutable-owner-or-bytes qualification remains. MediaId is still only a bucket. The source Arc clone copies a handle, not encoded payload, and gains no Source certificate. Sources: successor REPORT.md:63-67.

The existing ImageEntry gains only its previously proposed decoded-result Arc and keeps its actual refs. It gains no source/MIME owner and no traversal loan. XObject/SMask allocation, page/leaf order, actual decoder and complete per-occurrence emission remain as previously reviewed. The memo drops immediately after collection, successful collision replacement releases old source/MIME/value together. Unwind drops all owned rows normally. Extra strong edges, owned MIME capacity, map rows and decoded Arc metadata are now explicitly charged rather than called unchanged borrowed metadata. Sources: successor REPORT.md:67-75 and :226, actual writer.rs:525-556/:797-835.

The new discriminator requires actual source Arc counts at enrollment/collision/optional decline/drop and correct bytes/MIME across callback return, after full semantic/ref/SMask/leaf checks. It requires no unsafe pointer recovery, public walk signature change, new module, premature pre-scan or hidden expanded payload copy. Those actual controls and all compiler/target layouts remain unexecuted.

## Categories and retained boundary

Defects: 0. Smells: 0. Nits: 0.

No unaffected raster, Word/PPT text or CRC category was re-reviewed or recredited. Pass1's original bounded clean analysis remains in that original scope. The separate Engine media-registry reuse contract remains open, as the successor explicitly states. Public Arc migration/release compatibility, implementation, genuine semantic/work RED/GREEN, scope/artifact/control sensitivity, installed/typing/WASM/package/hash/pixel/native/error union, F286 mandatory/omission/private/lifetime/calibration/RSS and consolidated numerical gates remain pending. No prior302-byte/28-ID or held-All failure is removed.

Only this private review file was written. No original packet, canonical/source file or receipt was altered, and no compiler, parser, decoder, renderer, product import or runtime action was executed. Affected review ended.
