# F-X385 PNG fixture data pass1

**Verdict**: 1 fixture-data defect under common invariant Q1198, 0 smells, 0 nitpicks.

## Actual data inspected

Independent ordinary data-only inspection of worker `.claude/scratch/F-X385-remaining-source1-20261128/PNG-PRECHECK-FAILURE.json` and immutable `comparison.rs.before-PNG-correction`, SHA256 `69ddbffdbe32197bbc833c050478722a37dcbe7043b939a2a1160e96dbb11984`. Extracted the three literal arrays as data and independently checked PNG signature, chunk framing, CRCs, IHDR values and standard zlib decompression. No project module, donor script, image candidate, product or native operation was imported or executed.

## D1, Q1198, invalid image bytes do not qualify the promised valid-image premise

Citations: immutable `comparison.rs.before-PNG-correction:37033-37041` for the new common seed,`:37612-37618` for the alternate, and`:38249-38258` for R1. The explicit valid DrawingML image/chart premise is `.claude/plans/F-X385-design.md:152`, with real generated seed and media-edit obligations at`:167`,`:171`,`:176`.

The common69-byte seed and R1 literal are identical, SHA256 `a6e145eb57512c5784227fc7a9042c706855b0790526938f4b16c405024f1a4e`. Their PNG signature and final framing are intact. IHDR declares1x1,8-bit RGB, standard compression/filtering and no interlace. IHDR and IEND CRCs match. However, IDAT stores CRC `9edd2271` while its actual CRC is `67f0f7e7`, and decompression fails with incorrect data check. There is no successfully validated decoded scanline.

The68-byte alternate, SHA256 `e9b452a36e3519e299bb604458a254eb0c5268ddda12cee4771415751415890e`, has the same IHDR. Its IDAT stores `21bc3300` instead of actual `efa703b6`, and also fails zlib data checking. The following bytes do not frame a valid IEND: the next interpreted chunk length is73, with only3 available data bytes and no complete CRC. The complete PNG boundary fails. These independently derived observations match the frozen precheck record. This alternate is unrun preparation, not an earlier executed product input.

The initial frozen R1 array at `F-X385-R1-tests1-20261128/INSERTED.formatted.txt:4` has the same common seed hash. Thus the fixture-data defect also limits the valid-image interpretation of the previously observed R1 epochs. It is one common data invariant, not a separate product finding per occurrence.

## Preserved observations and corrected evidence scope

Previous compiler, XML/model admission, owner-local relationship/media byte retention, parsed complex Field/shared-run groups, faithful snapshot, guard/public Results, revision counts and custody assertions remain actual observations on their exact frozen bytes. The data finding does not erase those records or retrospectively change any child exit. It does invalidate a claim that those observations already exercised a successfully decodable valid RGB image. Matching stored media bytes and obtaining an admitted drawing model do not prove PNG integrity. Previous R1 guard/public correlation RED and core affected outcomes retain their exact XML/Field scope, while valid-image R1 predecessor/fixed qualification is still due. No repair correctness, pixel destination, application or native compatibility follows from this check.

## Bounded recommendation

Construct two distinct valid1x1 RGB fixtures as ordinary data, with explicit intended pixels. Independently verify signature, exact chunk lengths/order/final boundary, every CRC, legal IHDR, successful complete zlib stream with no trailing data, and the exact four-byte unfiltered scanline consisting of filter0 plus three RGB bytes. Bind each full file hash and decoded pixel result. Distinct compressed bytes without independently different intended pixels are insufficient for a media-change discriminator.

Correct only F385-owned fixture occurrences. Preserve all prior source and runtime epochs and do not alter unrelated legacy tests merely because the alternate was copied from one. Requalify the same bounded old-product R1 test with valid data, then the applicable current R1/current matrix, retaining typed Results, all original assertions and honest setup/error classification. Do not infer that the prior correlation error must recur or waive it if the valid recipe exposes another actual frontier. No source or native policy, lower equality, product parser, user contract, baseline hash or final oracle change is recommended.

Only this report was written. No source, test, fixture, plan, scratch, Git, target, compiler, executable or native operation was changed or run. Review END and report lease released.
