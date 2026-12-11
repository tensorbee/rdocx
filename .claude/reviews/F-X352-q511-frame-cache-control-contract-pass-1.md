# F352 Q511 frame-cache control contract pass 1

Independent finite factual diagnosis assessment. **Defects: 0. Smells: 0. Nitpicks: 0.**

I authored the earlier Body candidate and original Q460 control whose setup failed, and assessed the subsequent actual runtime. I did not author this separate diagnosis or execute Root's saved104 run. This pass assesses the new factual diagnosis and proposed control correspondence, not a source correction or my original assertion as a passing result.

## Evidence and authentication

Read HND first and complete FACTS/PINS. Inspected the actual ordinary assembly/fallback, normalized-opening path, canonical qualification producers, comparison prerequisites and cited existing comparison tests. Authenticated all pinned source/runtime/output references and both full manifests: runtime38 members and strict-source16 members remain exact.

FACTS SHA-256 is `6a0acc35ecacf7ce21b978f52a0d2638870d5498a562f74e436e626187f5d09c`. PINS SHA-256 is `21ef5c352c667814fc18f855184f867eb423249e4dd967d8c83f2a7053235d2d`. Metadata is treated as dated read/pinning context: HND/FACTS name the author-read42a098c0 epoch, while PINS records sole-plan `364a047dee4f499e6ec970d9bd538bedfd18b0a0de6c4a6573ab8cff552797dc` and progress `24bc6b66db28ad685797dc628977011f48379457dc92e2467ba17ee02cca810c`. Those latter files matched at authentication. No older hash is promoted to a perpetual current-sole claim.

N below is `.claude/scratch/F-X352-q506-q509-strict-source-revision2-20261121/prepared/crates/rdocx/src/document.rs`, SHA-256 `ea76a4ddad65d6e85d9aee57d1784d2ab797fdbd57370ac184df4022278a0a71`. F is `.claude/scratch/F-X352-q511-frame-cache-control-diagnosis-20261121/FACTS.md`.

## Assessment

The initial failure is accurately bounded. The actual ordinary serialize call at N:59359 is followed immediately by the failed positive expectation at N:59360. The saved control05 stderr records actual None versus expected Some(true). Later changed-owner and public save/reopen checks did not run. This is already Q511, not a newly duplicated finding.

The diagnosis correctly identifies a deliberate prerequisite. Ordinary assembly returns part=None at N:12022, with the whole-writer fallback similarly unassociated at N:11899. The normalized-opening path explicitly clears it at N:31722. The current-writer comment at N:31669 disclaims a flushed-part claim. proved_document_context requires self.part at N:12040 before comparing associated bytes, frame and partition. Therefore this particular None precedes the Body comparison and does not establish a Body metadata regression.

The recommended producer is actual existing private Document::canonical_source_from at N:32241. It validates resource limits, passes kept blocks only through offered_canonical_blocks, serializes the actual supplied model, then associates the record with a clone of that producer's own returned output. It returns Some only for a nonempty head. It is callable from the existing test module and requires no field injection, Source factory or public API. The instance alternative at N:31745 delegates to canonical_source_in, which similarly installs its own actual ordinary or scoped output copy. The diagnosis keeps their actual costs and Result/Option boundaries.

The proposed control sequence is discriminating:

- Retain ordinary output/record as a None negative, preserving the deliberate unqualified fallback.
- Obtain baseline through canonical_source_from on the actual cloned model, observe its Result/Option and require its exact output/model comparison to be Some(true).
- Change only the real model's Body root_attributes to B2, then require the qualified old record with OLD bytes to return Some(false).
- Obtain fresh B2 output through canonical_source_from with the old record offered through the actual producer, require B2 and the fresh record's exact-current positive, and separately require the OLD record to return None for different fresh bytes.
- Continue the original real public Body mutation, save/reopen, text/final-section and held-original assertions.

These cases distinguish a proved model mismatch from an unavailable part association. At N:12109 Body metadata participates in the actual shell comparison, and the loop at N:12117 still requires all child reads after a mismatch. The proposal preserves Some(false) versus later-unavailable None instead of treating an early mismatch as sufficient proof. The existing canonical-source and producer-source tests support this distinction without needing their larger setup or manually manufactured records.

The fresh kept-record path also remains genuine: N:11991 replaces context pieces when actual head/tail differ. The diagnosis does not claim that merely supplying Some kept forces reuse or grants currentness. Any real resource, normalization, missing record, false or unavailable comparison remains the next first feedback. F explicitly requires stopping and returning that actual result rather than silently reparsing a model, editing expected outcomes or assigning part. Thus positive qualification is a future test requirement, not a fabricated successful result.

Original fixture, text, B/B2, final13001/17003 geometry, held model/package and public save/reopen assertions remain required. No production None behavior, cache policy, input/Source allowance, equality authority or error handling is selected for change. The diagnosis is a coherent test-only correction direction while leaving independent source assessment and execution pending.

## Categories and disposition

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The finite diagnosis is suitable for Root to select a separately frozen test-only correction. It does not establish that the qualified positive or later B2/save/reopen checks will pass. Saved104's Q511 failure remains immutable, and unrelated runtime outcomes retain their own bounds. No source lease, production regression attribution, SourceReady, funding/provider/formal or final acceptance follows. Only this report was written, with no Rust/new execution, source/shared/live/target/controller/process/probe or held-tree change. End of pass.
