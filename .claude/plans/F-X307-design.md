# F-X307, Store compressed media and raw-copy unchanged ZIP entries

**Status**: completed
**Sprint**: S96.1
**Size**: M
**Depends on**: F-X284

Canonical design approved by Root after actual bounded independent reviews and semantic closure. Delivery remains pending and unclaimed. No source edit or execution follows. Frozen nonauthoritative proposal inputs and SOURCE_PINS.json are retained under `.claude/scratch/S96.1-design-inputs/static-design-batch-b-1` at capture HEAD2c7b0057. Revalidate affected source against the eventual consumer Base, especially F-X285/F-X286 and F-X290 integration, before claim and affected execution.

Q-S961-03 keeps all 26 stories in S96.1. This overrides F284's earlier capacity deferrals, not its source-fact caveats. Q-S961-04 retains the original four TOC sources and their missing proof. Q-S961-05 requires F286 repair before close, with no new carry. None approves a public API, profile, feature or output delta. Focused real work-count and functional diagnostics may coexist with other builds. Every qualifying elapsed/RSS observation runs once in the consolidated final campaign with authenticated ordinary artifacts, original cohorts/orders/thresholds and fresh host admission. No private size, counter or loaded-host observation is a timing pass.

## Problem

OpcPackage currently owns expanded Arc payloads and write_to303 serializes then deflates every entry. It retains no compressed-source bodies. zip9.0.3 provides by_index_raw and raw_copy_file, but raw copy explicitly does not revalidate CRC. Public parts maps can be edited directly, so a digest, stale part key or pointer identity alone cannot prove current bytes equal original compressed content.

## Spec reference

- docs/hld/04-opc-and-packaging.md, ZIP identity and container metadata, The package and Producer read and writer authority.
- docs/hld/12-testing-strategy.md, hash harness and archive controls.
- Locked zip9.0.3 read/zip_archive.rs623 and write.rs1195/1223, raw-copy unchecked metadata warning.
- F284 F307 actual ownership and output-change caveats.

## Approach

Retain existing expanded public parts and eager full entry decompression/CRC/name/limit/XML checks. Add only a private optional bounded compressed-entry cache in the existing package owner, using Arc<Vec<u8>> for each retained one-entry archive so candidate clones share only compressed immutable bytes. No Arc or Weak to the public expanded Vec is retained by this cache. The selected32MiB complete logical retained charge per package is a cache admission cap, not a new input limit: exceeding it uses ordinary writing. Count actual retained capacity in clone/history/drop/RSS.

After the existing mandatory archive/metadata reads have all succeeded, construct eligible retained one-entry archives through zip9 by_index_raw plus raw_copy_file on the actual validated archive, plus a separate real canonical recompression/equality proof before retention. Record capture, recompression and original-header reads as real work. The32MiB cap governs complete retained ownership, not total transient CPU/allocation. Optional capture I/O failure discards that cache entry and preserves the successful ordinary reader result. It never changes an earlier mandatory error. Eligibility requires the original normalized name and compression to match the intended output name and admitted Stored/Deflated domain, canonical deterministic timestamp/permissions/made-by properties, no comments/extra fields/ZIP64 ambiguity and a successful actual read to EOF. Other metadata cases keep ordinary writer fallback, not a metadata policy expansion. No raw archive is read instead of mandatory current entry checks. Optional capture failures cannot replace a preceding mandatory error.

Before raw writing, run existing zip_entries serialization/preflight in its original order. Independently inflate/read the retained compressed candidate and compare its complete actual bytes with the current entry bytes. CRC and exact equality are required. No retained uncompressed Arc/Weak shadow is added: either changes observable public Arc::get_mut behavior. Never authorize by hash or Arc identity. A changed current public map entry, mutable vector, content type or relationship must take ordinary emission. Metadata control parts always use existing serializers.

Raw-copy only eligible exact current payloads. stored media selection for ordinary new/changed entries is deterministic from existing part identity/content type for recognized already-compressed PNG/JPEG/GIF/WebP/TIFF/video media. Unknown content retains Deflated. This is container strategy, not a new image decoder or validation promise. Output order, fixed canonical metadata and atomic save remain. CRC/raw copy, encrypted packages/signature invalidation and reread semantics retain their current actual owners. Cache is never Source/Field authority.

This exact-copy/decompression proof deliberately does not promise zero CPU or a no-read save. A faster ownership identity alternative would need its own closed public-mutation/lifetime proof. Preserve same inflated bytes and all first errors before selecting a lower-cost alternative.

## Consumer map

| Rule | Entry points and outputs | Shared provider and caller policy | Lifecycle stages compared |
|---|---|---|---|
| Package read | from_reader_with_limits<R:Read+Seek> -> Result<OpcPackage> | Existing entry/resource/CRC/metadata order, optional cache only | Input, full parse, failure, clone |
| Package write | write_to<W:Write+Seek>(&self,W)->Result<()> and save(path) | Actual serialization before ZIP, exact current content proof | Save/repeat/direct public map mutation |
| Current parts | public parts/part_rels/content_types | No persistent Arc/Weak identity surrogate | Arc::get_mut/make_mut, replacement/remove |
| Facades | Word/PPT Native save/to_bytes and Python/CLI publishers | Existing stage+atomic path, signatures/classes | Open/edit/no-op/save/reopen |
| Encrypted/signed | Existing agile and signature owners | Actual canonical plaintext package and existing invalidation, no raw bypass | Decode, mutate, publish/refuse |

## Behavior contracts and evidence

| Surface or placement | Exact behavior and boundary examples | Primary source identity and location | Local discriminator or pending evidence |
|---|---|---|---|
| Equality | Exact inflated current data and CRC, no hash-only proof | zip9.0.3 raw-copy docs and package public maps | A307-1/2 |
| Metadata | Fixed original output policy, otherwise recompress | package.rs494 zip_entries, HLD04ZIP | A307-3 |
| Limits | Original entry/count/expansion/UTF checks unchanged. Cache cap triggers fallback only | PackageReadLimits and read path | A307-4 |
| Archive output | Intentional encoding differs, all payload bytes/relationships/classes equal | write_to/save/reread | A307-5 |

## Dependency readiness

F-X284 is actually done at its integrated local provider checkpoint f04357ff, with the complete reviewed ranking and final rider debt preserved. Approval alone is not implementation readiness. Shared owners must acknowledge the final canonical contracts. F285/F286 memory/Source protocols and F291/F294 comparison ownership are not replaced. No new formal dependency is silently added by a shared file or final evidence requirement.

## Acceptance criteria

| ID | Input or setup | Expected observation or refusal | Consumers | Local test | Final gate or pending evidence |
|---|---|---|---|---|
| A307-1 | Valid unchanged compressed medium and original XML, repeat save | Actual no recompress only after exact current read proof, inflated full bytes equal | OPC/all facades | fx307_rawcopy_keeps_current_bytes | Full archive/schema/package union |
| A307-2 | Same part key/length with changed byte, direct public Vec edit, digest collision bucket | Changed data emitted, no stale raw content. Arc mutability unchanged | Public package and Native candidates | fx307_public_mutation_cannot_reuse_old_body | Source/error/held/private ordinary union |
| A307-3 | Noncanonical timestamps/comment/extras/ZIP64 or alternate name | Existing canonical output/fallback, no new arbitrary metadata | ZIP writer | fx307_rawcopy_eligibility_keeps_metadata | Cross-host ZIP corpus |
| A307-4 | Corrupt CRC, lying sizes, encrypted/large/cache cap boundary | Same first refusal or successful full fallback, cap not input refusal | Reader/save | fx307_limits_and_crc_are_not_cached_proof | Resource/IO/atomicity union |
| A307-5 | PNG/JPEG/media vs unknown part, Word/PPT create/open/edit | Deterministic stored/deflate method, exact payload and API outputs | Native/Python/CLI | fx307_stored_media_and_atomic_save | Declared delta/hash and calibrated RSS |

## Test matrix

| Case | Modes or state combined | Expected difference or agreement | Wrong implementation rejected |
|---|---|---|---|
| Stale bytes | Same Arc-owning map changed through actual get_mut before save | Correct changed output | Pointer/hash-only raw admission |
| CRC | Original bad CRC beside valid entry | Original read refuses before optional cache | Raw copy trusting central CRC |
| Cache cap | Below/above32MiB same inflated public package | Same semantics and no new refusal | Cache admission as resource authority |
| Metadata | Canonical empty extras versus unknown ZIP64/extra/comment | Ordinary writer fallback | Raw-copy preserves unapproved container metadata |
| Lifecycle | clone, edit one, save both, drop last | Correct independent outputs and bounded cache ownership | Shared mutable compressed history |

## Rejected alternatives

- Whole-archive preload before existing limit checks changes resource and error order.
- Raw-copy CRC is not validation.
- Keeping a strong/weak uncompressed shadow changes public Arc mutation behavior.
- Digests, extensions or unchanged part names are not byte equality.
- Retaining arbitrary ZIP metadata is outside existing canonical policy.

## Test plan

**Test gate, verbatim**: regression with a declared and reviewed hash-harness delta.

| Timing | Category | Test | Asserts |
|---|---|---|---|
| Local | Regression/count | Existing package.rs module and facade carriers | Actual old recompression work RED after full byte/semantic success, fixed qualified raw/stored path |
| Local | Negative/source | CRC/size/name/publicmutation/cap controls | No read/error/authority omission or new accepted metadata |
| Before baseline | Delta review | Source-linked container method/fullZIP manifest | Only declared encoding differences, no payload normalization |
| Final | Integrated | Archive/schema/Native/Python/CLI/atomic-save corpus | All inflated members/classes/first errors preserved |
| Final | Consolidated memory/time | Fixed compressible/media/new/unchanged histories | Actual retained cache+expanded memory, no zeroCPU claim |

Use existing test modules and integration entrypoints. No extra test binary, binary fixture, worker-wide suite or per-story external oracle campaign. Deterministic work controls count actual completed scans, copies, decodes or jobs, not constant function-entry tokens. A source compile failure is not semantic RED. Public success and full semantic checks precede the intended old-source work failure. Final measurements preserve each original ordinary baseline and full public boundary.

## HLD impact

- docs/hld/03-architecture.md
- docs/hld/04-opc-and-packaging.md
- docs/hld/12-testing-strategy.md
- docs/hld/15-build-and-toolchain.md

## Risk routing

Parser/serializer/container, cached read facts/public mutation, bounded memory, encrypted/signature packages, shared families and performance rows apply. CRC/decompression and per-entry/aggregate limits remain actual. Package-size/semver/WASM checks are final. Fixed32MiB is a proposed optional retention cap for Root technical review, not a customer limit or permission to alter F286 budgets.

Any new retained cache or work owner must be reconciled with the existing F286 ordinary/private equivalence, omission, calibration/history and capacity accounting before implementation of that representation. It is not renamed mandatory, omitted from census or granted Source credit by this draft. Transient parallel work must be released at public return. Root owns any necessary closed F286 composition amendment, preserving every failed receipt and the user-required repair-before-close decision.

## Hash harness

Declare and review the intentional complete-ZIP byte/compression-method delta before any baseline operation. scripts/hash_harness.py334 hashes INFLATED selected OOXML members, not full DOCX ZIPs. Therefore the expected49-key changed set is empty if only F307 container bytes change, and7pixels remain identical. Retain separate fullZIP SHA/method/size receipts proving the intentional delta rather than force a fake harness update. Any changed inflated/XML/PDF/PNG key blocks this story. No baseline recording before this exact disposition is reviewed.

## Implementation checklist

- [x] Root selected the finite whole contract and precise F286 composition amendment below.
- [x] Revalidate source pins, actual dependencies and shared file leases before claim. Claimed at f93cf5c4 after F-X299 integration, zip 9.0.3 already locked.
- [x] Freeze bounded source/config/input and genuine predecessor work/functional controls before the repair.
- [x] Implement only the closed mechanism in existing files. Preserve mandatory readers, error order, atomicity and ownership.
- [x] Run unique affected local RED/GREEN controls and scoped checks, with actual build/artifact/semantic outcomes recorded separately. Recorded in `../reviews/F-X307-scoped-verification.md`.
- [x] Update exactly the HLD worklist, then obtain an actual independent microscope. Pass 3 clean.
- [x] Adopt accurate feature-local metadata, pass affected cheap checks and validate the actual scoped final-acceptance handoff against source Head `bdb38c061fc2705841195cc726fc773d86a0ddec`.
- [ ] Integrate applicable local evidence with final numerical, memory, public/typing, schema, WASM, archive, hash and pixel debt explicit.

## Contract closure

No public operation is inferred from a similar name. Every changed producer is mapped below to its actual consumer and observable failure/positive controls. Unknown optional proof declines to the existing complete path. A prefix or cache hit never supplies missing Source, Field or resource authority. No method, budget or threshold is implicitly changed by this proposal. Old reported times, estimated memory multiples and stale target sizes remain external claims, not current evidence. Unresolved rows below block approval where marked.

## Open questions

None. Engineering assumptions above are proposed for Root technical review, not separate user policy decisions.

## Optional compressed-entry custody and decline

Use a private vector of owned exact entry names and Arc-owned one-entry
archive bytes in the existing OpcPackage. Include vector capacity, retained
name capacity, archive Vec capacity and Arc backing metadata in the
proposed 32 MiB logical retention cap. Check each growth and retained
capacity before publishing a cache entry. An unproved charge or failed
optional reservation declines retention. Capture scratch and rejected
growth are separate transient allocations. Keep names in the exact output
name domain and preserve duplicate-name and authored alias handling from
the mandatory reader and zip_entries.

A cached archive which fails to reopen, inflate, verify CRC or match the
actual current serialized entry takes ordinary emission. Do not propagate
a private optimization failure as a new package error. Generic custom-I/O retains the complete old writer and error phases.
The selected concrete-buffer raw path propagates actual errors after starting
its fresh internal writer. Never retry that writer in place.
Perform all optional read and equality qualification before the raw write.

The cache holds no older cache, package model or expanded payload owner.
Clone shares only its compressed archives. Replacing or removing a part
retires any locally reachable stale entry when the package updates it.
Direct public map mutation may leave a stale compressed candidate, but the
next write must compare it against current bytes before use. Bound retained
stale entries under the same total cap. After a new source read or reread,
retain at most the current package's qualified candidates.

Register the new optional production retention with F-X286's ownership and
absence controls before implementation. Account actual compressed backing,
metadata, clone edges, drop behavior and read/capture/save scratch. Preserve
the existing mode subjects, failed receipts and numerical budgets. The
cache supplies no source capability, owner identity or mandatory history.
The selected exact source contracts below close design scope. Actual target/
compiler/request applicability and byte/ownership controls remain due.


## Whole-contract approval and exact mechanisms

Root selects the core, physical-header/Stored and whole constructor/observer
contracts under `.claude/scratch/S96.1-design-inputs/f-x307/`. Core REPORT is
`3e61e95643c504f2c0613b666a76110164b3fccf8a7e19b6458a1787d8b1d082`,
header REPORT is
`9c0d16b1678c69bbf07ba47862ee505abd979df1e01b9328de5eade53e3581cf`,
and whole successor2 REPORT is
`7df58ccc38cd935920772984ee0ddf62cc956855e44064fda5ebf51af1472554`.
The actual bounded core/header reviews are clean. Whole review1's D307-T1/O1
remain preserved. Actual affected review2
`../reviews/F-X307-whole-contract-retention-pass-2.md` closes those findings
with zero defects, smells and nits. No inherited author input receives fresh
self-review credit. The following complete callable/lifecycle/charge/proof
clauses are normative. Author proposal language is selected by this paragraph,
without implementation or runtime credit.

The selected PUBLIC additive Rust API is OpcPackage::write_to_buffer with
signature `pub fn write_to_buffer(&self, output: &mut std::io::Cursor<Vec<u8>>)
-> Result<()>`. Generic write_to remains generic with its old custom-I/O
phases/classes. Empty-position0 buffers use fresh internal staging and a moved
successful cursor, while nonempty/nonzero uses the complete old generic path.
Canonical compressed-stream proof makes raw cache presence irrelevant to
complete ZIP output. No pointer, hash, model or Source inference substitutes.

## Exact private owner and capture placement

Proposed existing OpcPackage field: compressed_entries: Vec<(String,Arc<Vec<u8>>)> in package.rs. Each String is the exact intended output entry name. Each Arc owns one complete, immutable, one-entry ZIP archive. No expanded Vec Arc/Weak, older package, typed model, origin identity or cache-to-cache link is retained. The vector is optional retention, not source provenance. new() initializes it empty. Fixed field storage is counted even when empty.

Keep the existing generic reader signature. Add capture code inside that existing function AFTER every existing mandatory operation, including the final ContentTypes::from_xml used by content_types_source, has succeeded. Construct the mandatory successful package first in a local. The original archive still has its original reader loan and actual entry index. No additional generic reader API is proposed. A raw capture failure, canonical comparison failure, optional reservation failure or cache-cap decline returns the already successful mandatory package. It cannot suppress or precede a mandatory parse/resource/CRC error.

Initial capture applies only to actual ordinary package parts, not ContentTypes or relationship entries. Match the mandatory normalized key to exactly one intended output name and require actual file.name_raw()==output_name.as_bytes(). An original dot path, leading-slash rewrite, decoded alias, ambiguous name, directory/symlink, unsupported compression or encrypted member declines. Conservative initial raw eligibility can require ASCII names and flags zero, leaving non-ASCII names on the unchanged writer. This is a cache qualifier, never an input refusal.

For a qualifying Stored/Deflated source member, reject comments and any extra_data_fields element and reject ZIP64 size/feature cases. Require both sizes below ZIP64_BYTES_THR, actual file size equal to the already read current payload length, correct current intended method and canonical options. file.options() returns an Eq SimpleFileOptions at read/zipfile.rs:343. Compare it to the actual ordinary base options with ONLY the explicit default platform system/external attributes filled for the readback comparison. Do not compare the unnormalized default's None fields against readback Some fields and accidentally qualify nothing.

Current defaults are source-real: FileOptions::default uses compression_level None, large_file false, alignment1, no encryption/comment/extra and DateTime::default_for_write at write/options.rs:532-552. Actual entry construction uses default regular0644 permissions, DOS on Windows and Unix otherwise, external attributes derived from that regular mode, and flags derived from actual name/comment at types.rs:288-377 and format/functions.rs:117. Stored uses version10 and Deflated20 at format/functions.rs:75-114. The workspace requests only deflate-flate2-zlib-rs, not ZIP time, at Cargo.toml:89-91. Still compare actual options at each output call. Do not introduce a fixed Unix-only metadata promise or assume a different feature graph has the same timestamp behavior.

The public extra iterator is not a full audit of every original physical local header. Do not claim it proves all original local bytes are canonical. The substantive proof is equality of the NEW emitted one-entry archive with the canonical writer archive below. Unknown original local/central metadata must not survive as arbitrary output. Literal stronger original-header rejection, if retained in the final plan, needs an actual physical-header predicate rather than invented getter coverage.

## Bounded one-time canonical proof, no global preload

Perform these optional steps one candidate at a time after the mandatory read:

1. Compute checked S = source_compressed_size + 2*output_name.len() + 98 for an ordinary one-entry archive with local30, central46 and EOCD22, exact names, no extras/comments/ZIP64/alignment. This is a bound for the selected retained archive, not all input ZIPs. All usize conversions and name limits must hold. Reject metadata outside the domain before relying on S.
2. Allocate a scratch Vec with try_reserve_exact(S), record actual capacity and zero its length to S. Use Cursor<&mut [u8]> over that fixed backing for ZIP9 raw_copy_file(original_archive.by_index_raw(index)?), then finish. Bounded output exhaustion declines. Record final cursor position and truncate the Vec to that length without claiming the capacity shrank. No ordinary error escapes from this private capture.
3. Independently use the SAME exact output name and ordinary policy options, the already fully read actual current bytes, and a second fixed scratch of length S. Run the SAME ZipWriter start_file/write_all(current)/finish sequence as ordinary output. This is real optional recompression work, not a CRC/hash marker or zero-copy claim. If canonical output exceeds S, a reservation fails, finish fails or the resulting archive differs, decline and drop both candidates. Do not allocate an unbounded substitute or preload the whole archive.
4. Require complete one-entry archive byte equality, not just compressed size/CRC. Only then retain the original raw-captured archive, discard canonical scratch and enroll the exact owned name under the quota. This proves the retained stream and emitted one-entry metadata equal canonical output for those bytes/options. It also rejects truncated raw copy even if io::copy itself stopped without a size error.

The 98 constant has no ZIP64/unknown-extra allowance. Actual finalized lengths and all capacity arithmetic must be tested. Failed optional work remains real work. No source capability is created by this proof, and the mandatory expanded parts remain the sole current public payloads. No compressed source preload precedes limits.

## Exact current-byte qualification and raw output

One concrete private helper in existing package.rs is sufficient: cached_entry_matches(archive_bytes:&[u8], output_name:&str, current:&[u8], options:SimpleFileOptions) -> bool. It uses concrete Cursor<&[u8]> and ZipArchive. It verifies one entry, exact name, intended method/options, canonical metadata and size, then uses ordinary by_index and bounded streaming reads to compare EVERY current byte. Use a fixed stack chunk. After exactly current.len() bytes, require a nonempty-buffer read returning zero so CRC is checked. Length mismatch, extra output, malformed archive, read/CRC failure or unequal bytes means false. Do not retain an expanded shadow, hash identity, caller Arc or model proof. A failed comparison may decline early because no raw output will be authorized.

For a positive candidate, open its raw entry BEFORE starting output for that entry. A fallible private open/qualification error takes the ordinary emission branch before raw output. Once raw_copy_file begins writing an entry, never retry the same writer in place or mask its actual error. Each cache candidate is immutable through its Arc, and the selected archive/entry loan stays alive through the raw write. No borrowed ZipFile escapes that lexical owner scope.

The current generic write_to<W:Write+Seek> retains no raw-copy branch. Its original start_file/write_all/finish stages remain. The intentional deterministic per-entry Stored/Deflated policy, once closed, is common to both paths. Root-selected additive API candidate:

    pub fn write_to_buffer(&self, output: &mut std::io::Cursor<Vec<u8>>) -> Result<()>

This is explicit new Rust surface requiring design/API review. For nonempty or nonzero-position supplied output, call the unchanged generic writer, preserving its existing append/overwrite behavior. For a genuinely empty position0 buffer, serialize/preflight first, create a FRESH INTERNAL Cursor<Vec<u8>>, run the qualified mixed canonical/raw sequence, finish successfully and MOVE that cursor into output. No clone, type test, specialization, new trait/module or caller-defined writer executes in this accelerated branch. Failure leaves the supplied empty output unchanged and returns the actual error. Vector growth/panic behavior and target usize limits are not redefined or called a portable physical cap.

The generic I/O distinction is substantive. The old payload write_all maps io::Error directly to OpcError::Io, while raw_copy_file wraps its body-copy error in ZipError, mapping to OpcError::Zip. Sources: package.rs:310-313, error.rs:6-12 and ZIP write.rs:1141-1153. Header/finish errors already use Zip. Blanket unwrapping would change those. Keeping the generic path intact avoids inventing a phase-classification wrapper. Concrete internal Vec writing has no custom fallible Write implementation. It still propagates actual Zip/input/finalization errors and panics and may not fall back after output begins. Generic fault-injection and concrete input/refusal controls remain required.

Per-entry equality composes at actual output offsets: both paths emit the same canonical metadata, compressed size/body and CRC. Alignment is1 and per-entry large_file isfalse in this domain. Prefix offsets and final directory order therefore agree. Any global ZIP64 directory fields generated from actual package count/offsets must be checked against ordinary output, not silently disabled. Use the actual current base options, so an options change declines a stale candidate. This is a source-level composition argument requiring real byte controls, not a runtime observation.

## Actual bounded consumer migration

| Current source site | Concrete-buffer candidate and preserved sequence |
|---|---|
| package.rs:291 save | Existing complete in-memory staging uses the new buffer API. write_atomic_file and actual filesystem errors remain after successful complete ZIP. |
| package.rs:359 reread ZIP fallback | Preserve note_reread_zip_write, actual fallback condition and complete from_reader. Change only the fresh buffer producer. No fast-reread authority from the cache. |
| package.rs:539 write_encrypted_to | Produce canonical plaintext through the concrete API before unchanged encrypted publication. Existing authentication/invalidation and output atomicity remain. |
| Native Word document.rs:28189 to_bytes | Preserve staged_current_output, normalized reopen, byte work accounting, then actual receiver assignment only after byte success. |
| Native Word :27266 to_bytes_as | Preserve resource/stage/class/signature work and actual from_bytes validation after the complete buffer. |
| Native Word :28013/:28015 saves_as ZIP fallback | Preserve first document before second, actual full output comparison and error order. Same-package fast proof remains unchanged because cache use cannot change bytes. |
| Native Word :28584 reopen_staged no-baseline branch | Preserve real ZIP/read, limits, provenance/ID checks and all later carry work. |
| PPT lib.rs:4284 to_bytes, :4324 saved_package_read_back fallback, :4392 to_bytes_as | Preserve saved_package/signature/model work, actual ZIP counters, real readback and class semantics. |

These are actual existing fresh Cursor<Vec> callers. The proposal does NOT claim every package save or embedded commit accelerates. Generic File/custom Write callers, Word fragment constructors at document.rs:1513/:1562/:1688, PPT embedded.rs:532/:1445 and other existing ZIP producers can remain on the generic path in this finite first contract. They must produce identical final bytes under the same deterministic policy. Any later migration requires its own caller/error/counter applicability, not an automatic global replacement.

The new buffer API and changed package.save implementation must be named in HLD04 and public compatibility uses. Python/CLI remain consumers of their existing Native to_bytes/save paths, with no new Python method, callback or stream route. Actual held/public API proofs are still unperformed.

## Retention quota, clone, mutation and drop

Keep the proposed 32*1024*1024 logical retention ceiling, with no input-limit increase. For Entry=(String,Arc<Vec<u8>>) charge:

    size_of::<Vec<Entry>>() + rows.capacity()*size_of::<Entry>()
    + sum(name.capacity() + archive.capacity() + ArcVecBackingLayout)

The row capacity includes String and Arc handle storage. ArcVecBackingLayout includes the Arc allocation's atomic counters, alignment/padding and owned Vec control, separately from the Vec byte backing. Do not count only compressed length or omit empty cache fixed state. The local pinned std source uses repr(C,align(2)) ArcInner with strong/weak Atomic<usize> then data at alloc/src/sync.rs:392-408. A target-specific checked layout expression must include both atomic fields, padding before Vec, trailing alignment and the explicit minimum alignment2. It must be bound to the actual eventual toolchain, not a fabricated portable header size. Actual allocator rounding/metadata and RSS remain separate physical qualification.

One bounded enrollment design is to reserve the optional row vector once after mandatory read, with requested row count at most min(eligible_count,remaining_cap/size_of::<Entry>()). Record actual capacity and decline the entire optional vector if its fixed backing already violates the quota. Never grow that retained vector after enrollment. Allocate each name and candidate archive off to the side with fallible exact requests, then inspect actual capacities and total checked charge before publishing a row. Reject and drop over-cap scratch rather than increasing the cap. Capture/canonical scratch, archive parser/inflater state and rejected reservations are transient ledgers outside the retained quota but inside final memory accounting. No physical-memory bound is inferred from 32MiB.

A clone shares only compressed Arc backings. Its own rows/names and complete mandatory package fields remain real copies as declared. An explicit Clone implementation, if needed for fallible optional enrollment, must clone every current mandatory field in the existing order, then attempt the optional cache. Optional failure can leave it empty because all output remains canonical. It cannot fail the public Clone or change mandatory fields. Account each package's reachable logical charge conservatively and actual physical shared backing once under its real owner graph. Default Debug must not accidentally add raw cache bytes to the prior package field representation. Implementation must preserve current derived-field coverage, including ContentTypesSource/trusted_baseline, and revalidate F295/F299 clone instrumentation.

Controlled set_part/remove_part retire the affected exact output-key candidate AFTER the existing successful map operation, without changing returned expanded Arc ownership, resolver aliases or mandatory error order. It is valid to reborrow the actual resulting stored key for optional pruning rather than add an expanded Arc owner. Direct public map mutation can leave a stale candidate, it stays within the same cap and ALWAYS requalifies against current output bytes. Changed type/relationship metadata cannot reuse a stale method/options proof. Metadata entries themselves are never cached. A stale entry is no source capability.

New reader success constructs only its own qualified cache. ZIP reread constructs a new current cache after full mandatory read. Fast reread may keep only previously qualified entries that still match its current ordinary parts/options AFTER its old mandatory normalization succeeds, or conservatively drop those optional candidates. It must not carry an older cache chain, history model or expanded owner. Last strong cache/drop behavior is distinct from retained package/Document/handle lifetimes. No new Weak is selected.


## P: tentative capture, then original physical audit

Keep the previously proposed optional capture and canonical equality one candidate at a time, after all mandatory parsing. The retained row remains `(String, Arc<Vec<u8>>)`. Before consuming each actual `by_index_raw(index)` entry in `raw_copy_file`, record its real `header_start`, `central_header_start`, initialized `data_start`, compressed/uncompressed sizes and intended output name association. Also record the actual original archive `central_directory_start()` once before consuming it. Require initialized data start, checked conversions and the old conservative ASCII name/flags0/regular-file/unencrypted/Stored-or-Deflated eligibility. Do not invent data start from logical part offsets.

Candidate rows are TENTATIVE until the following audit. Keep a transient parallel descriptor for each enrolled candidate, in the same order, with actual offsets/sizes. Descriptor reservation is fallible and capacity/bytes are recorded as transient optional storage. Failure declines the affected candidate or the whole optional cache, not the mandatory package. It may not publish a cache row lacking a descriptor. The existing retained32MiB formula still includes row/name/archive capacities. This temporary descriptor is not retained after successful audit and cannot become source history.

Once all candidate raw-copy/canonical-proof work has finished and no ZipFile loan remains, consume the actual archive with `archive.into_inner()`. Its type is the existing `&mut R` from `ZipArchive::new(&mut reader)` at package.rs:131. Conduct this audit IN the existing generic `from_reader_with_limits` body, reusing its Read+Seek parameter. No new generic API, new dependency, unsafe metadata restoration or archive reindex is required. Keep the successful mandatory package in a local throughout. The original reader is consumed by this API, and no new externally visible reader-position guarantee is introduced.

For each tentative row, its already proved canonical one-entry archive supplies expected headers. That archive was created with fresh Cursor position0, selected ordinary options, exact intended output name, no extras/comments/alignment/ZIP64 and whole-archive equality. Read its header slices with checked bounds. Its local header starts0, its central header starts `30 + name_len + compressed_size`, and its total length is `98 + 2*name_len + compressed_size`. Require those exact checked positions, signatures and finalized lengths. These are the finite one-entry envelope already used by the canonical proof, not a general ZIP parser or arbitrary archive formula.

The audit uses fixed `[u8;30]` and `[u8;46]` buffers and a fixed small name-comparison chunk. No Vec sized by an untrusted original header field is allocated. All additions, usize conversions and read ranges are checked. `Read::read_exact` handles partial reads. A failed seek/read, overflow, mismatch or unknown condition means false and removes that optional row. It is never returned as a new OpcError from the already successful mandatory read.

| Original physical fact | Exact predicate |
|---|---|
| Local fixed header | Seek actual recorded local header offset and read30 bytes. Require local magic and ALL30 bytes equal the proved canonical one-entry local header. Thus version, flags, method, raw DOS time/date, CRC, both32-bit sizes, exact name length and zero physical extra length all match. No normalizing invalid time to ZIP's default. |
| Local name/data start | Read exactly the known intended ASCII name length in fixed chunks and compare every byte to that same name. Require recorded actual data start equals checked original header offset+30+name length. No alternate decoded name, dot/leading-slash alias or uninspected local extra bytes. |
| Central fixed header | Seek recorded actual central-header offset and read46 bytes. Require central magic. Require bytes0..42 equal the canonical one-entry central header0..42, covering exact made-by/needed versions, flags/method/time/date/CRC/sizes, name length, extra length0, comment length0, disk0, internal attributes and external attributes. |
| Central offset | The canonical one-entry local offset is0, whereas the original is generally nonzero. Decode original central bytes42..46 as LE u32 and require exact equality to the recorded actual local-header offset. Reject sentinel/ZIP64/overflow. This deliberately declines prepended-origin ambiguity rather than assuming relative offsets are physical addresses. |
| Central name/ranges | Compare its exact name bytes in fixed chunks. Require checked data end does not reach beyond the archive's already recorded central-directory start. Require this entry's central-header offset is at/after that directory start. Short/unknown ranges decline. No arbitrary original central extra/comment is trusted or copied. |

The fixed layouts above are primary-source facts from locked `zip/src/format/blocks.rs:148-204` (central46 including magic) and `:218-263` (local30 including magic). This is safe byte slicing and little-endian decoding, not a packed-struct cast. Do not add an unsafe Pod dependency or copy ZIP-private structs. The exact same output name and method must tie canonical headers, raw candidate, descriptor and public current part. No output-key-only lookup may cross-associate candidates.

After literal audit, drop failed tentative rows and their Arc/name/descriptor edges. Publish only the remaining rows and then discard all descriptors and metadata views. It is also correct to decline the whole optional cache on an audit I/O failure. Keep current successful package fields unchanged. Future repeated ordinary output still performs the existing complete current-byte/CRC/options qualification before any raw output, as required by the earlier contract. Physical original-header acceptance does not replace that proof.

This consumes the original archive only AFTER raw capture. It does not call an imagined `ZipArchive::get_mut`, cannot retain a loan after consuming the archive, and needs no reopening/recompression beyond the already declared canonical proof. Actual extra read/seek attempts and all failures are real optional work. Header/name reads are bounded per candidate by `76 + 2*name_len`, excluding the earlier raw/canonical work. Failed exact reads may perform less. Descriptor rows/capacity and final Vec compaction remain actual transient work, not zero-cost input admission.

No claim is made that the original archive's global comment, entry ordering or unused padding bytes are canonical. They are not retained by a one-entry rewritten candidate. The predicate governs original per-entry metadata and the exact bytes eligible for the selected canonical output. Original input remains readable when this qualifier declines. A changed/stateful generic reader is not granted immutable Source authority. Only a candidate whose actual captured archive equals canonical current output and whose observed headers meet the predicate is retained.

## S: one exact common output-method policy

Propose a private substantive function in existing package.rs, with no public signature change:

```rust
fn entry_compression_method(&self, output_name: &str, ordinary_part: bool)
    -> zip::CompressionMethod
```

Call it only AFTER the existing complete `zip_entries()` succeeds and before each existing `start_file`. In the current exact producer, ordinary payload rows are `Cow::Borrowed`, while ContentTypes and relationship rows are `Cow::Owned` at package.rs:506-527. Determine `ordinary_part` from that real current producer variant, not a filename-only guess or reread cache. Preserve `zip_entries`'s public tuple API. If this producer later changes its role representation, its callers and this predicate must be revalidated. Metadata remains Deflated regardless of a misleading authored MIME declaration.

For an ordinary emitted name, obtain the actual content type through `self.content_types.content_type_for(&format!("/{output_name}"))`. This uses the same explicit leading-slash query shape as current `is_xml_entry` at package.rs:790-794. It does not normalize the stored package or alter emitted names. `ContentTypes::content_type_for:195-207` preserves actual override-first then default-extension resolution, including existing deterministic ASCII-insensitive key winner at content_types.rs:361-369. Keep its source semantics, including public direct-map edits. This adds a real short-lived name String allocation and real resolver work, not a persistent relationship/MIME index.

Take the actual final filename extension without the dot. Compare extension and MIME using ASCII case-insensitive equality ONLY. Do not trim either string, accept MIME parameters, rewrite names, sniff/decode payload, import oxml-media into oxml-opc or change graph validation. Require BOTH columns of exactly one row:

| Actual filename extension | Resolved MIME | Chosen method |
|---|---|---|
| png | image/png | Stored |
| jpg or jpeg | image/jpeg | Stored |
| gif | image/gif | Stored |
| webp | image/webp | Stored |
| tif or tiff | image/tiff | Stored |
| mp4 | video/mp4 | Stored |
| Anything else, absent MIME, mismatched pair, parameters or nonordinary entry | Any | Existing Deflated |

This exact table is PROPOSED encoding policy, not a newly observed compression property or preapproved universal video rule. The five image families, extensions and MIME spellings are actual `oxml-media/src/lib.rs:182-246`, video/mp4 is an actual classified container at:142. `application/mp4` and `audio/mp4` are recognized by that media signature helper but are not video rows in this finite policy. Unknown video types retain Deflated. BMP/SVG/EMF/WMF, opaque binary and XML remain on the old method. TIFF and MP4 can contain different compression arrangements, so this choice does not assert every such payload is already compressed or always smaller under Stored. It is an intentional deterministic container strategy to test under the original acceptance, not a speedup/RSS law. A broader compression-ratio or codec policy is not invented here.

The resolver is not a media admission check. Invalid/mislabeled payload bytes already accepted by ordinary OPC serialization stay accepted, and every original downstream consumer keeps its real type/signature/decoder refusal. An authored MIME mismatch merely selects Deflated here. No new error is returned from a method-choice helper.

Use the SAME helper in ordinary generic output and the proposed concrete-buffer output. For optional read capture, only ordinary package parts qualify, with intended name equal the current serializer name, and the same helper selects the intended method for canonical proof. An original Deflated PNG is not eligible for raw-copy once the selected intended output is Stored. Recompress/store its current bytes through the ordinary branch instead. Subsequent reads of canonical Stored output can qualify. A candidate captured for one method cannot survive a later MIME/suffix policy change through stale options.

Generic custom-IO stages/error classes remain exactly as the earlier contract, with only the intentional per-entry method choice. The concrete-buffer API's separate publication/atomicity contract is unchanged. Metadata/order/current bytes are not changed to manufacture a cache hit. A Stored row has unique body bytes, but still requires mandatory original read/CRC, original-header eligibility, canonical metadata and exact current-content proof. No Arc pointer or central CRC alone is enough.

## Finite controls, no invented runtime

Extend the existing OPC and facade integration carriers, without a new binary/module or input campaign:

| Control | Decisive requirement |
|---|---|
| Canonical ordinary source | Fully successful mandatory read before capture. Deflated unknown/XML and Stored selected-medium candidates pass exact canonical/full-output equality with cache present/absent and generic/concrete writers. Genuine prior recompression work is observed only after semantics. |
| Physical local extra only | Actual local extra length/bytes with central extras absent. Mandatory ordinary read can succeed, optional row declines. The parsed extra iterator cannot falsely authorize it. Main/package bytes remain exact. |
| Physical central extra/comment only | Real raw central lengths, including unknown extra IDs or unparsed trailing bytes. Optional row declines even if the public parsed iterator is empty. No metadata is propagated. |
| Local-central disagreement | Name, raw time, flags, method, CRC, sizes, attributes, offset and bounds checked independently. Preserve actual mandatory refusal if it occurs first. If ordinary read succeeds, retain current package and decline only cache. Do not label a mandatory error a cache success. |
| I/O and capacity | Fault after mandatory success during original local/name/central reads leaves the complete successful mandatory package unchanged and no partial qualifying row. Checked offset overflow/ZIP64/name limit declines. Real retained/transient capacities remain accounted. |
| Table domain | Each six Stored row families plus uppercase spelling, override/default conflicts and unknown/mismatch/parameter cases. Assert actual emitted per-entry method AND all inflated member bytes, not only unchanged49-key hashes. Metadata with misleading image MIME stays Deflated. |
| Public mutation/history | Same-key/same-length byte edit, MIME-only change, rename/remove, clone/drop, repeated save and cache omission use current policy/content. Same canonical full ZIP regardless cache presence. Direct public maps cannot retain the old method/stream. |
| Original output controls | Same generic header/body/finish error stages, concrete empty/nonzero buffer behavior, actual to_bytes/saves_as/reopen/atomic save/encryption and original Source/Field/resource/held paths. No new readback shortcut. |

These are finite source-derived control requirements, not executed fixtures. Some malformed ZIP alterations may already fail the mandatory reader and therefore are negative first-error controls, not promised cache-decline positives. At least one real mandatory-success local-only/central-only metadata case is needed to prove the optional branch actually runs. Actual eligibility activation must precede absence/savings credit.


## Concrete retained charge

In existing package.rs define private pure `fn compressed_archive_backing_request_bytes() -> Option<usize>`. It computes the checked pinned Arc counter-prefix layout extended by ACTUAL `Layout::new::<Vec<u8>>()`, then padded. The owned Vec byte allocation is charged separately by archive.capacity(), not by compressed length. The request relation is to sized default-allocator Arc::new(Vec), which is the sole new row producer. Arc::clone shares that same backing. No arbitrary public Arc constructor becomes a cache source.

Use actual compiled AtomicUsize layouts and the pinned repr(C,align2) request relation, with the currently source-qualified aarch64/macOS/64-bit/atomic target cfg. Other targets can decline optional retention until corresponding source applicability is closed. No numeric Vec/Arc header is guessed. Stable code has no compiler-commit predicate or public Arc-layout getter: the helper computes declared logical arithmetic, and its ACTUAL request meaning must be authenticated for each compiler/library/target artifact. Do not invent a runtime version subprocess, hidden proof bool, build script, MSRV increase or portable allocator/RSS guarantee.

The exact retained quota remains checked fixed Vec state + actual rows.capacity()*actual Row size + sum(name.capacity + archive.capacity + actual Arc<Vec> backing request). This includes row Arc/String handles once, not twice. The existing fallible fixed-capacity enrollment and actual-capacity postchecks remain. Unknown applicable request, overflow, reserve/canonical/physical/read failure declines retention without replacing mandatory success. Tentative descriptors, two bounded canonical/capture scratch buffers, temporary inflate state, old/new allocation peaks and mandatory expanded/output roots remain separate real transient/physical accounting. No old32MiB,64MiB, entry, input or RSS threshold is raised.

## Whole ordinary lifecycle selection

- new/Default/with_main_part initialize an empty cache. Reading constructs only its current newly qualified cache after mandatory success. Flat OPC builds no compressed rows without a real ZIP source.
- Clone copies every existing mandatory field in its existing order and exact ownership, then may share qualified compressed Arc backings using bounded optional row/name enrollment. Optional refusal leaves cloned mandatory state correct and cache empty. Preserve Debug's old mandatory view rather than dump compressed bytes or new policy facts. Never add an expanded owner/Weak.
- Controlled set_part/remove_part prune the affected exact candidate AFTER their old successful mutation. Direct public maps can leave a bounded stale candidate, but current output ALWAYS requalifies complete actual bytes/method/options before raw use. No mutation epoch or source checksum is authority.
- Select the conservative allowed option for successful FAST reread: AFTER all existing graph/metadata/XML/readback work and the original trusted_baseline update succeeds, drop the optional compressed rows. Do not transplant from read or pretend a fast metadata reread observed an original compressed header. Errors retain the original owned error/drop behavior. This is optional performance decline, not altered current output.
- ZIP fallback reread retains original fallback condition, note_reread_zip_write, full writer, rewind and mandatory from_reader. Its newly read cache may qualify only through the full normal capture/header process and the inherited retention fact below. No older package/cache chain.
- Engine/font/image owners are not changed by package cache. Native staged/held/parsed clones and PPT Parsed retain their REAL package edges. Drop/cache retirement is not proof all expanded package or held payload bytes disappeared.

## Exact private-overlay-only authority

The shipping API has NO retention flag, setter, global policy or diagnostic export. The final F286 overlay already has the sole Native `MEMORY_POLICY: OnceLock<MemoryPolicy>` and actual `memory_policy_install`/`memory_omits` at held Source16 document.rs8153-8191. Extend THAT existing authority with the proposed endpoint `PackageCompressedEntries`. No lower-crate global, environment switch, thread-local mode, callback selector or independent PPT startup authority.

Add exactly one PRIVATE-OVERLAY-ONLY per-package constructor fact alongside the ordinary compressed rows:

```rust
// Absent from shipping source/API:
memory_compressed_entries_retention: Option<bool>
```

None is unbound setup, not Normal. Some(true) may attempt the ordinary optional mechanism. Some(false) forbids new retained compressed metadata. The fact is immutable after initial binding, copies/moves with actual package, and drops with it. Fixed diagnostic field size is authenticated/charged/calibrated separately. It never replaces Source, expanded bytes, trusted_baseline or a mandatory ID.

One private-overlay Native helper is the ONLY derivation:

```rust
pub fn memory_compressed_entries_retention() -> bool {
    !memory_omits(MemoryPolicy::PackageCompressedEntries)
}
```

Reexport it in the same PRIVATE Native lib.rs diagnostic export list as existing memory_policy_install/endpoints. It requires the existing successful immutable startup install. Shipping has no helper. Native callers invoke this helper. internal lower operations inherit their existing package fact. Caller literals/second selectors are prohibited by the source-bound private producer/call audit. The returned scalar is transport, not a new startup policy.

### Real pre-capture constructors and no late clearing

The neutral crate cannot call upward into rdocx. In the PRIVATE overlay expose substantive bound reader entrypoints in EXISTING package.rs:

```rust
pub fn memory_from_reader_with_limits<R: Read + Seek>(
    reader: R, limits: PackageReadLimits, retain: bool,
) -> Result<Self>

// Same existing agile/target availability, no new encryption API in shipping:
pub fn memory_from_encrypted_reader_with_limits<R: Read + Seek>(
    reader: R, password: &str, limits: PackageReadLimits, retain: bool,
) -> Result<Self>

pub fn memory_bind_compressed_entries_retention(mut self, retain: bool) -> Self
```

The actual reader implementation must receive Some(retain) BEFORE reaching optional capture. Preserve the complete existing mandatory body, including the final second ContentTypes parse. Only then check/consume the bound constructor fact and choose whether optional capture runs. Do not build a cache, return it to Native and clear it afterward. Generic real readers include File and Cursor today, not speculative new generic consumers.

A precise private-only placement may factor the existing whole read body into an internal function taking `Option<bool>`: unchanged public from_reader/open wrappers enter it unbound, while the explicit private constructor enters Some. An unbound reached successful read fails PRIVATE SETUP qualification before ANY optional capture instead of silently selecting Normal. This setup failure is not a new ordinary OpcError, input refusal or passing omission receipt. Mandatory invalid-input errors still occur at their real preceding reach points. Qualified existing Native public operations must route to the explicit bound variant, so valid setup has no new user-visible error.

The encrypted variant executes actual existing decrypt_package at package.rs112 first, then calls the same bound plaintext constructor with the SAME fact and original limits. No ciphertext capture or missing authentication/limit/CRC/metadata work. Native open keeps its original File::open error order before the bound reader. Infallible new/Default/with_main_part can initialize None because no capture exists. the consuming binder checks None, cache len/capacity0 and untrusted hand-built baseline, then sets once BEFORE publication/clone/readback. It must refuse rebinding or binding a read/captured package, even when rows happen to be empty. It does not clear rows to fake pre-capture omission.

Private clone and reread require a bound fact and inherit it. A mismatched self/read fact in private reread is invalid setup, not a new ordinary compatibility refusal or a reason to choose a favorable branch. Internal fallback `from_reader` receives the inherited self fact explicitly. No call returns to an unbound generic constructor after writing. Successful fast reread drops rows under both Normal and omission as selected above. Private write_to_buffer and compressed-state observations reject unbound receiver qualification. generic custom IO still preserves its original mandatory phases and does not authorize a raw cache.

### Current real caller roster

| Existing source path | Binding/carry and preserved actual continuation |
|---|---|
| oxml-opc/package.rs89 open,95 from_reader,107 encrypted-with-limits,117 bounded read | Shipping unchanged. In private qualification Native callers use explicit bound reader variants. Original standalone wrappers are unbound and cannot receive constructor/omission credit. All shared mandatory body/error code remains actual. |
| package.rs696 new,707 with_main_part,1189 Default | Empty cache. Private Native hand-built package binds once while still uncaptured/untrusted. Ordinary direct mutable maps remain public. |
| package.rs337 reread,359 fallback, final trusted_baseline success451-458 | Inherit self fact before fallback read, preserve actual serialize/read order, clear optional rows only after successful fast reread. No baseline cache transplant. |
| Native document.rs8917 new_word_package | Bind actual with_main_part result immediately using sole Native helper, before its real style/type setup escapes. Document new/new_with_profile24955/24962 and clone/staging/parsed paths then carry actual package fact. No optional cache created by new. |
| Native document.rs27215 open,27223 encrypted open,27246 encrypted bytes,27253 bounded bytes | Actual File/Cursor and limits/authentication preserved. Replace only lower reader route with bound constructor before capture, then actual from_opened_package/from_package admission27336-27356. Python/CLI keep their current public Native factory calls. |
| Native field.rs5410 template fragment branch | Real explicit package read for ScopedDocumentRead binds before capture, then keeps actual from_opened_package with evaluation.operation/main/related Source. Other fragment branch uses Document::from_bytes. No source-import reader omitted. |
| Native flat_opc.rs443 | Bind empty new package before existing graph write/admission and native model publication. No fictitious original compressed source. |
| Native redaction.rs255 embedded workbook,1744 serialized postscan | Both actual Cursor reads derive the same Native fact before capture, preserving NESTED_LIMITS/current limits, invalid-workbook wrapper, integrity and postscan first errors. A nested XLSX is still a neutral OPC owner, not an excuse to retain under All. |
| Native document.rs28005 saves_as,28189 to_bytes,28554 reopen_staged | Clones inherit, both reread operands bound. Fallback reopen via public from_bytes_with_limits27253 binds before fresh capture. Preserve first document before second, resource/stage/source/private ID guards, debug independent actual to_bytes oracle and receiver assignment only after success. |
| PPT lib.rs3186 stored validator,4055 open,4062 encrypted open,4067 bytes,4083 encrypted bytes,4049 default-template new | Ordinary production callers remain explicit. Existing F286 startup policy is NOT in rpptx. Private initial-entry qualification must use the Native-derived transport bridge below, or that route remains unqualified. No silently default-retaining constructor or invented old PPT PythonAll subject. |
| PPT lib.rs4320 fast readback,4326 ZIP fallback,8153 imported/readback reread. from_read_package4090/Parsed | A bound initial package's fact follows actual stored package/Parsed/clone. Internal fallback constructor inherits that package fact, not a new global lookup. Fast reread clears rows only at old success. Mandatory graph/readback/commit unchanged. |
| Generic/fragment/embedded ordinary producers intentionally left on generic writer | Existing Word fragment ZIP producers1513/1562/1688 and PPT embedded.rs532/1445 retain generic output/IO semantics. They can emit the common Stored policy without raw acceleration. Newly opened bytes still use a bound reader if reached in qualification. Test-only package factories are not a production constructor claim. |

The actual Native document tests begin at55120. Test-only direct OpcPackage constructions after that boundary do not enlarge the production roster. The separate Field/FlatOPC/redaction production sites above are deliberately included. This is a pinned lexical/consumer worklist, not a claimed whole Rust call-graph execution.

### Explicit standalone/PPT bridge without a reverse dependency

The same Native private export can supply the immutable scalar to a Root-owned direct neutral-package companion. For a PPT companion, expose only a PRIVATE-overlay admission on existing Presentation:

```rust
pub fn memory_from_read_package(package: OpcPackage) -> Result<Self>
```

It first verifies the package already has a bound constructor fact, then executes the existing actual from_read_package body. It neither sets another flag nor clears/rebuilds a cache. The Root-controlled private host obtains retain from Native's sole export, opens the real input through the explicit neutral bound reader (File/Cursor/decrypted as applicable), then calls this actual PPT admission. That host can link the existing Native/PPT crates as a diagnostic consumer without adding an rpptx->rdocx or neutral->Native production dependency. Subsequent actual PPT public mutation/save/readback/clone calls inherit the same package fact. No new shipping PPT/OPC/Python constructor is selected.

This bridge names an implementable route, not an existing compiled helper, a new numerical subject or completed installed dual-module test. Original direct standalone/PPT public constructors in the private artifact cannot silently claim full-mode calibration if they were unbound. Missed/unbound paths are a setup gap/failure, not an All exception. Original F286 deciding subjects are Word/installed Word and keep their original public calls. their Native wrappers bind internally. New standalone/PPT functional ownership companions, if used to exercise this neutral owner, are distinctly labelled and carry actual constructor/source receipts. They are not a replacement for original25 subjects or a new RSS threshold.

### D307-O1: exact private observation and immutable-fact access

Select this precise PRIVATE-OVERLAY-ONLY return transport in existing package.rs:

```rust
pub fn memory_compressed_entries_state(&self) -> (
    Option<bool>, usize, usize, usize, usize, Option<usize>,
    Vec<(&str, usize, usize, usize, usize, usize, usize)>,
)

pub fn memory_compressed_entries_retention(&self) -> bool
```

The state tuple's fields, in order, are bound constructor fact, actual row len,
actual row capacity, actual size_of::<Vec<(String,Arc<Vec<u8>>)>>() control,
actual size_of::<(String,Arc<Vec<u8>>)>() row, checked logical backing request
from compressed_archive_backing_request_bytes, and ONE observation row per
actual retained entry in stored order. Each observation row is exact borrowed
name &str, name.capacity(), archive.len(), archive.capacity(), the sized
Arc<Vec<u8>> backing address as usize from Arc::as_ptr, Arc::strong_count and
Arc::weak_count. The address identifies that actual backing only within this
process/census lifetime, not across processes or mandatory semantic identity.
Unknown request is None, never zero. Unbound fact remains None in this observer
and fails qualification, never interpreted as Normal. Empty cache reports real
zero len/capacity only if actually zero, fixed inline costs stay nonzero.

The borrowed name lifetime is tied to self through return elision. Creating the
observation Vec copies only borrowed name references and scalars. It adds no
String, compressed payload, Arc clone or Weak and holds no cache history. Its
own actual transient capacity belongs to outside-measurement diagnostic work.
The private observer cannot mutate package/rows and cannot be retained by the
controller after the actual package loan ends. Backing address plus actual
capacities joins shared clone/Parsed/staged/held package roots in the existing
physical allocation census without adding an observing strong/weak edge.

Native's EXISTING memory diagnostic collector calls this method on each actual
Document.package and existing retained Parsed.package root it already visits,
plus existing staged/clone/held package roots while their real lifetimes apply.
It serializes borrowed name and scalar facts into its already-owned diagnostic
record, releases the borrow before returning, and records the path of each root
and row edge. It records the new state under PackageCompressedEntries, it does
not add these fields to the31/30 mandatory comparator or compare addresses
across processes. Additive root/row diagnostics are collected after the real
phase operation, outside deciding timing/RSS sample intervals under the original
protocol. Standalone/PPT companions call the SAME lower method on their actual
bound package roots through existing private host access/diagnostic code,
without reaching lower private fields or inventing an owning payload accessor.
Their observation/source identity remains distinct from Native original subjects.

The second method returns the ACTUAL Some value only and refuses None as private
setup failure. It reads no mode, environment or global state, never rebinds or
clears a cache, and is substantive immutable constructor-fact transport for the
real internal read consumers below. Shipping source has neither method.

### D307-T1: inherited internal PPT read transport

In the PRIVATE overlay add one substantive existing-module helper on Presentation:

```rust
fn memory_from_bytes_inheriting(bytes: &[u8], from: &OpcPackage) -> Result<Self>
```

It obtains retain from from.memory_compressed_entries_retention(), then executes
OpcPackage::memory_from_reader_with_limits(Cursor::new(bytes),
PackageReadLimits::UNBOUNDED, retain) and the SAME existing from_read_package
admission. No Native lookup, new selector, cache clear, upward dependency or
alternate model validation is involved. Both original Self::from_bytes sites
below also use unbounded limits, so this preserves their read/admission policy.
Keep all preceding writer/preflight/error and following inventory behavior.

At refresh_autofit lib.rs4936, AFTER the successful complete package.write_to
of the actual staged package, pass the actual emitted bytes and &package to
this helper. Keep the second autofit_inventory(&candidate,&package,None,false)
and all proposed-owner geometry/errors before publication. Do not use a
remembered receiver flag when the actual staged package supplies it.

At add_default_notes_master_in_place lib.rs10162 pass DEFAULT_TEMPLATE and
&self.package to this helper at the old first template read point. This
transports the receiver's actual bound fact into the NEW template read before
capture. Preserve missing-master errors, template theme/resource/graph copy
and all notes/relationship publication. This closes BOTH real notes-slide and
import callers that reach the same existing helper at10073/10532.

The already promised no-Parsed reopen at lib.rs8150 explicitly uses this helper
with actual emitted bytes and &package after its original writer succeeds.
The saved_package_read_back fallback at4326 obtains the inherited fact from
its ACTUAL local package after saved_package and successful write/rewind, then
calls the bound lower reader directly and returns the same OpcPackage. All
other previously selected reread/clone/bound initial bridge clauses stay.
Original public initial constructors and stored validator3186 remain separately
unbound/unqualified in the private artifact, with no invented installed-PPT
All receipt. Qualified internal operations may not fall back to those routes.

Affected finite controls must activate real refresh_autofit Shape revalidation
and notes creation/import on a bound deck lacking notes master, in Normal and
PackageCompressedEntries omission. Prove bound facts BEFORE their actual new
reader capture, no literal policy fallback, complete output/first errors and
old receiver atomicity. Include no-Parsed readback/reopen and nested templates.
The observer control holds real cloned packages sharing a nonempty archive:
actual backing addresses join, strong counts are unchanged before/after
observation, no Weak is added, every real capacity contributes to the declared
ledger, and omission has zero row len/capacity without hiding inline costs.
These are required future tests, not executed observations or extra RSS subjects.

## Proposed exact F286 amendment text

> Add PackageCompressedEntries as a separately named OPTIONAL retention boundary for actual OpcPackage compressed one-entry rows, including row/name/archive/Arc allocations, constructor fact, clone enrollment, fast/fallback reread, controlled pruning, direct-map stale qualification, save/reopen, held/parsed/staged roots and final drop. Retain all original25 Native endpoint identities, subject inputs, provider/source gates, mandatory31/30 comparator, BindingPieces obligations, source/private callbacks, calibration/history/loan/COW/drop and original deciding numerical protocols. Do not relabel an old endpoint as this new owner.
>
> The sole existing immutable Native startup authority derives constructor retention before any optional OPC capture. The private lower fact is inherited by actual package operations, never supplied by a second selector or an ordinary public flag. PackageCompressedEntries, NativeAll and PythonAll suppress optional row-vector enrollment/canonical-capture/header-audit retention work and carrying/cloning such rows wherever the qualified graph reaches this owner. Mandatory expanded reads, limits, decompression/CRC/XML/metadata/readback, source/Field checks and common deterministic output-method policy remain unchanged. Necessary operation-local original ZIP reader state and canonical output buffers are not an omitted retained cache or a hidden substitute history.
>
> Real nonempty Normal activation precedes absence credit. Compare complete final-source Normal/omitted mandatory state, current public values, earliest errors and COMPLETE ZIP bytes under the same common method policy, not just inflated selected hashes. Count every surviving shared compressed backing/edge and actual transient scratch. Unactivated subjects show no saving. Original25/font-only subjects are not altered to manufacture package-cache activity. No new RSS subject, ordering, aggregation, threshold or allowance follows. Preserve the actual302-byte LocalCell,28-ID BindingPieces and held All failures until separately repaired and qualified.

This is proposed canonical amendment wording. No endpoint registry, comparator or overlay was edited here. EngineMediaRegistry/F300/F306/F298 owners must compose in the final full census without hidden closures or double spending. No new unrelated gate is introduced.

## Full A1 through A5 and unchanged verification

| Original criterion | Finite existing-carrier proof retained, with this composition |
|---|---|
| A307-1 unchanged compressed/current payload | Actual mandatory success, canonical/physical eligibility, then genuine raw emission under write_to_buffer. Generic remains old writer oracle. Normal/omitted complete ZIP bytes equal. Real completed recompression sensitivity is distinct from setup/type failure. capture's one-time proof recompression is counted. |
| A307-2 current public mutation | Existing direct Arc::get_mut/make_mut/same-length/name/type edits and stale rows use full current-byte/CRC/options proof, never retained identity. Clone does not add an expanded root. Hold original/readback/current packages and compare actual bytes/errors. |
| A307-3 metadata/output canonicality | Reviewed literal local/central header, names, flags, raw timestamps/attributes/extras/comments/offset cases, plus original successful-reader declines. Per-entry eligibility does not prove global ZIP64 count/offset composition. Whole-output equality controls remain due. |
| A307-4 limits/CRC/resource/omission | Old limits, CRC and earliest reader errors precede optional choice. False retention skips ALL optional capture/enrollment/physical-audit work, with rows never seeded. Exact cap/overflow/reserve/read failure and bound/unbound/clone/reread/new/nested/All custody controls remain part of existing endpoint/equivalence process. No new user threshold. |
| A307-5 Native/PPT create/open/edit/save | Common exact Stored helper and declared intentional full-ZIP method delta. explicit write_to_buffer consumer migration. generic custom IO unchanged stages. Actual Word/PPT/installed/CLI/reopen/atomic/encrypted routes keep old APIs/first errors. Private bridge scope is labelled, not an original public-call execution claim. |

No extra exhaustive campaign or prefix full-suite is added. Use the already specified existing OPC/facade regressions, current-byte/canonical/raw-header positives and negatives, bounded work controls and existing F286 source/activation/census/lifecycle/ordinary-private process. Actual source/control/producer/artifact/profile/feature pinning, implementation microscope and scoped checks remain the normal lifecycle. Type/layout/Send/concurrency is not claimed by a source-only proposal.

Intentional Stored/full-ZIP output changes require their own labelled reviewed behavioral commit before baseline operations. Expected inflated49 hash-key deltas and seven pixel deltas remain empty for container-only work. Final full ZIP/ZIP64/package/archive/signature/encryption/schema/public/installed/typing/WASM, full F286 mandatory/equivalence/All/calibration/history/RSS and consolidated timing gates stay pending at final composition. No baseline was moved or run. Actual target request applicability and all new methods are unimplemented and need source review/qualified execution, not invented predesign observations.



Root semantic closure covers all A307-1 through A307-5, generic/concrete
writers, direct public mutation, mandatory read/CRC/preflight, Source/Field/
signature/error and held roots through selected mechanisms or full fallback.
HLD03/04/12/15 and all risk riders remain. No formal edge or F307 LOCAL provider
gate is added. Actual source/type/layout controls, semantic-before-work tests,
implementation microscope, complete ZIP/ZIP64/installed/CLI/schema/archive/
typing/WASM/package and every original F286/calibration/history/RSS/numerical
gate remain due. Inflated49 keys/seven pixels are expected unchanged. The
separately labelled container method/ZIP delta grants no baseline waiver.

## INT engineering clarifications, 2026-11-12

D-F307-1. With the specified Cursor over a fixed scratch, an entry whose
canonical recompression overflows S makes zip 9.0.3 print a finalize failure
to stderr from ZipWriter drop. A shipping library must not print. The scratch
for both capture and canonical recompression is therefore a private bounded
writer over the same fixed S backing, implementing the standard Write and Seek
traits, that records overflow instead of failing so finish always completes.
An overflow flag declines and drops the candidate exactly as bounded
exhaustion did. Capacity, the S formula, the decline rule and every other
contract stay unchanged. No new public type, trait, generic or file.

D-F307-2. Stored media changes complete package container bytes as this plan
declares. A test that pins a full PPTX or DOCX container SHA, such as the
POWERPOINT_SHA256 pin in word_and_powerpoint_chart_pixels_are_identical, is
updated only in the labelled behavior commit, with a receipt proving the
member set is unchanged, every inflated member is byte-identical and only
compression methods and container sizes differ. Inflated harness keys stay
unchanged as already declared.

D-F307-3. Reads whose package is discarded (Word validation, PowerPoint
read-back and validation, the redaction post-scan and the rpptx-py theme
source read) must not pay the optional capture cost found by microscope pass 1
S1. They cross crates, so the shared read body is reached through one new
doc-hidden public method, OpcPackage::from_reader_with_limits_unretained,
following the existing doc-hidden reread and same_package_as convention. It is
additive, runs exactly the same mandatory reads, limits and errors as
from_reader_with_limits and only skips capture. The ZIP reread fallback keeps
capturing as plan line 269 requires. This addition is recorded for the release
notes and the strict SemVer check. The debug-only doc-hidden
end_package_work_observation now returns eight work rows instead of six,
adding capture attempts and raw copies. It does not exist in release builds and
is recorded here for completeness.
