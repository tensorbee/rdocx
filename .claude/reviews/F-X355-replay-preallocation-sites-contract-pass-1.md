# F355 replay preallocation sites, contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: clean factual placement inventory and narrow decoder clarification. It does not establish enforceable preallocation, source readiness, two-pass funding or B1/B2 closure. Only the new field_text_review-authored REPLAY-PREALLOCATION-SITES note is independently assessed here. Earlier reviewer-authored recommendations/proposals and earlier reports are context, not independently reapproved.

## Source authentication

Authenticated `.claude/scratch/F-X355-current-design-20261120/REPLAY-PREALLOCATION-SITES.md` at SHA-256 `2932bd0d4f635819949037dacedd764f0cb5a8aa80e29e2321b563ea288ee453`. Direct reads match all four canonical pins: Native document6ba15d67, lower text77b779b1, lower document3863ab1f and Ruby5b8e46db. This is the canonical paragraph-owned Ruby epoch, not mutable private F358 source. The note states this boundary at `:5` and `:16`.

All four cached quick-xml0.41.0 source hashes also match the note: Cargo.toml0e7df0b5, attributes.rs c46448f1, encoding.rs5bbe8ef8 and escape.rs988fdcfe. Workspace Cargo.toml:92 requests0.41 without added features, cached Cargo.toml:50 has empty default features, and the inspected workspace crate manifests do not request quick-xml encoding or escape-html. The note correctly limits this to manifest-based current-input evidence, without asserting arbitrary downstream feature unification. See its decoder section at `REPLAY-PREALLOCATION-SITES.md:40`.

## Decoder and earlier iterator allocations

The actual attribute iterator maps byte ranges into a borrowed Attribute value at `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0/src/events/attributes.rs:485` and `:693`. With encoding disabled, decode performs UTF-8 validation and returns borrowed text at that package's `src/encoding.rs:123`. The standard normalized-value method selects predefined entities and depth1 at `src/events/attributes.rs:205`, retaining a borrowed result or moving the owned normalization at256.

The successful XML1.0 normalization bound is properly narrow. The normalizer requests String capacity value.len at cached `src/escape.rs:640`. Predefined/numeric replacements and XML1.0 whitespace normalization do not expand successful output beyond encoded attribute bytes on this route. Native into_owned copies a borrowed result or moves an owned one. Raw attribute length is therefore available before successful normalization allocation, rather than a post-copy measurement being called preallocation. This does not bound actual allocator capacity, every error allocation or other encoding/entity feature routes. The note explicitly preserves those limits at `REPLAY-PREALLOCATION-SITES.md:44` and `:46`.

Duplicate iterator state is a separate, genuinely earlier allocation class. The cached iterator stores key ranges at `src/events/attributes.rs:1030`, pushes small-tag ranges at1151, and initializes/inserts hash state at1169 before another range push at1190. These operations occur inside iterator next before Native receives the returned attribute, including namespace attributes Native may later skip. A Native check after receipt cannot certify those allocations in advance. The note neither disables duplicate checking nor claims exact capacity or unchanged duplicate/malformed-error order has been proved. See its explicit inventory debt at `REPLAY-PREALLOCATION-SITES.md:48`.

## Actual placement and conditional error boundaries

The worklist at `REPLAY-PREALLOCATION-SITES.md:18` matches the source producers. Native clones inherited/prospective scope before scanning at `crates/rdocx/src/document.rs:3905`. Start/Empty and End resolution clone frames at3921 and3963. Namespace application first receives the attribute, validates its name, copies it, decodes its value, retains overwritten entries and pushes at3256. The snapshot then owns resolved names, attribute arrays, joins and start/end/payload strings at3869 and3928. A bound based on later successful lengths does not prove earlier iterator/decoder/frame allocations were prechecked. Eager fallible scanning can move errors, and the note leaves that as a stop rather than selecting a new priority.

Marker generation completes before candidate filtering and matched flags at Native4459. marker_multiset_matches retains its unequal-length false before allocation at4484. Its bool return is not silently converted into a new fallible refusal. The three alternate-owner branches at4544/4568/4592 intentionally turn certain snapshot/marker errors into ambiguity. Replay snapshots precede structural comparison and conditional marker work at4829. Treating all these conditional calls as an eager preparation pass would change reached behavior, which the note correctly does not authorize.

The hidden model clone remains a precise unresolved seam at Native11759: successful ordinary emission or actual scoped copy is followed by BodyContent::clone into a staged Arc. Native cannot derive Field-private copied alternatives merely from public visible instruction/cache state. A check of the resulting Arc would be late, and no callable lower-private preflight or public seam is approved. This is explicitly retained at `REPLAY-PREALLOCATION-SITES.md:34`, not presented as solved by the inventory.

Fresh-context outer ordinary bytes clone before the inner helper at Native10501/10505, so a check only inside the inner helper misses that copy. In assembly at11868, ordinary capacity calculation, head copy, kept-root mismatch return, tail copy and changed-frame cache branch retain distinct positions. record.part at31622 is another full-part byte copy or actual repeat_source transport, not another model clone. No borrowed-assembly or deferred-publication equivalence is asserted.

## Admission, funding and remaining proof

Lower `crates/rdocx-oxml/src/document.rs:14648` derives ancestor/root/item admission arithmetic and compares needed with allowance at14692 before its owned frame/model path. This is not a cumulative debit for every replay allocation. Actual Field operation/output state remains at lower text3057/3512. compose_sources at lower document7348 performs fallible assembly/admission/coverage work before its actual publication-copy reservation at7364. repeat_source at8410 performs identity/sticky/coverage and metadata preparation, then reserves at8455 before bytes.clone. Metadata before that reservation is not thereby prebounded or newly funded. The note preserves those distinctions at `REPLAY-PREALLOCATION-SITES.md:52`.

Peak live storage and cumulative work are correctly separated at the note's line60. Old/current records and overlapping transient buffers coexist, while per-owner candidates can drop between owners. Rejected candidates and all reached alternate scans still contribute work. Equal-value deduplication or unique-source-byte counting cannot replace actual occurrence costs.

No new non-Field ledger, Source membership, allowance, quota, API, third emission or changed existing error policy is selected. Typed-emitter coverage, actual root correspondence, exact reader/iterator capacities, error-preserving placement, hidden clone sizing, same-operation conservative/final funding and conditional cache/assembly equivalence remain unproved. Those explicit hard stops align with Q378 at `.claude/plans/F-X355-design.md:159` and `:163`. No finding is manufactured for acknowledged unperformed proof.

No product source, earlier proposal, canonical metadata, compiler/test or remote/process action occurred. Only this fresh report was written. Review ends here with B1/B2 hard.
