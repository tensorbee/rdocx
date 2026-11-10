# F-X287 note custody, affected microscope pass 5

**Reviewed**: Immutable v8 implementation after the separately adopted D5 contract. Four paths differ from actual post-format v7, with 111 insertions and 77 deletions. Scope includes the helper/caller, extended existing root lib control, two-case cohort and42-outcome applicability record.

**Verdict**: 0 defects, 0 smells, 0 nitpicks in the affected source. D5's pass4 counterexample is corrected at source level. No v8 runtime pass or complete acceptance is asserted.

## Defects

None.

## Smells

None.

## Nitpicks

None.

## Required aspects

The immutable source root is `/private/tmp/rdocx-s961-f287-implementation-1/native-green-frozen-8/source`, abbreviated `S` below.

**Correctness, 0 findings.** `S/crates/rdocx/src/comparison.rs:6302` replaces the token collectors with a paired predicate. It parses actual left/right trees and finds both actual endpoint spans. Its only caller, same_root_note_metadata at6379, first checks complete persisted identity, part, qualified MainBody role and exact own endpoint bytes. Equal lexical bytes justify reading one endpoint's lexical names and values while comparing both actual scopes. No model equality or fabricated marker supplies authority.

At6367, the finite union of actual prefix names is checked without a token grammar. Any changed nonempty prefix whose spelling occurs anywhere in a decoded unknown value makes identity unproved. Unary, repeated-colon, digit/dot/hyphen, Unicode and entity-decoded components are covered. Prefixes absent on both sides cannot introduce a binding delta. Changed default meaning plus a nonempty unknown value remains conservatively relevant at6360. False results use existing collision reconciliation. Paragraph orphan matching and all other comparison/Source/Field/property paths remain unchanged.

**Contract, 0 findings.** The temporary scope adjustment at6322 inserts implicit standard xml only when absent. It does not overwrite an explicit illegal binding or mutate source. Removing an empty default binding at6323 implements no-namespace equivalence. QName comparison at6337/6348 leaves unprefixed attributes independent of the default namespace. Qualified Word id/name alone remain scalar at6353, after their actual prefix meaning agrees. Actual note/source validation still precedes the optional identity proof. Parsing and evaluated attribute decoding retain Result propagation. No syntax whitelist, Source credit, owner inference or error retry is added. Full real relocation closure and the existing false/publication paths are unchanged.

**Panics, 0 findings.** Endpoint slicing follows an exact node-span match in the same freshly parsed source. Fixed endpoint arrays and the two temporary scope maps are paired directly. Missing spans/openings, UTF-8 and attribute decoding errors return errors. No new untrusted ordinal, unchecked numeric conversion or allocator capacity calculation is introduced.

**OOXML, 0 findings.** Effective namespace adjustments stay inside the comparison proof. Raw declarations and endpoints remain exact. Actual endpoint-local shadowing wins, implicit/explicit standard xml agree, and absent/empty defaults agree. XML decoding precedes value scanning. No expression schema is invented. Changed-prefix scans and temporary maps have finite input-derived work, with no new retained cache. Their real cost and allocation remain unmeasured and subject to existing resource obligations.

**Tests, 0 findings.** The existing root lib control at `S/crates/rdocx/src/comparison.rs:25268` retains previous QName/list/bound-unbound/default/shadowing checks. The table at25347 challenges -q:Thing, foo::q:Thing, a-q:Thing, a1.q:Thing and character-reference variants. It keeps own endpoints fixed while changing inherited q, then checks absence, actual local shadowing and a genuinely unused addition. Unicode/entity variants follow at25355. Positives at25365 and25369 distinguish effective XML meanings from raw declaration-list representation. Tests use actual parsed markers and the real predicate, so a later generic refusal cannot conceal a missing dependency. They are unexecuted on v8.

**Structure, 0 findings.** One private helper and its single production caller change. No new API, module, file, trait, generic, model field, format, cache or authority is introduced. HLD03/12 describe the adopted conservative proof and retain final debt.

## Cohort and source applicability

REUSE_APPLICABILITY.md SHA256 `3199e816383c9a1f35ba5f70fe744c37442719f44e09e83e4eb853d4761b182b` correctly retains two affected cases at5: the extended root lib case and existing public root compare/append integration case. The latter reaches root matching despite unchanged test bytes.

The remaining37 integration and5 lib outcomes are source/caller reuse, not v8 executions. The branch argument at reuse7 distinguishes new outputs and paragraph/Revision roles from imported ownerNone MainBody reconciliation. Root-resolution/append/reopen controls exercise unchanged readers, selected-unit, settlement, allocator and writer paths. The other5 lib cases concern unchanged property/Field/source projections, diagnostics and endpoint publication. This is consistent with the exact production delta. It does not assert all240 equality or replace final composed qualification.

The frozen controller retains its existing source/tool/config/artifact/receipt mechanism with the new input manifest, one integration and one lib case, fresh output, a two-artifact producer and earned affected checks. Formatting is restricted to comparison.rs. No v8 compiler or execution result is consumed here. Actual post-format applicability needs its exact formatter receipt and delta when produced.

The actual v6 integration38 PASS, lib5 PASS/1 FAILED and corrected v7 lib1 PASS/check0/Clippy0 stay at their old source maps. Pass4's counterexample stays historical rather than becoming an invented executed RED. Those local outcomes cannot establish a v8 gate.

## Authentication and remaining debt

Manifest `f0b529d91c22ba938d958637d68cbbf5c32ed6f1d73c75fe1db8a17bfebe3c5f` authenticates all247 members. All240 entries match their frozen source copies and manifest map. All49 fixed external hashes match. Independently comparing actual v7 post-format copies gives comparison.rs83 insertions/70 deletions, plan16/0, HLD03 11/6 and HLD12 1/1. Other236 inputs are exact. Correction patch hashes to `f1d74ac59ba949164b519aea2729690c759c94978f1b74ba4cdcb76c0d9334ca`. Report hashes to `0af2714f3c831141c11b77ecafc819861a736d313c115e21cacff12e28a7fb7a`.

Comparison hashes to `b945ab1a5f4eeb55db5070df8de76f0fab05b427be08e428eb29602373f2a843`. The copied adopted plan is `77550231b3cfe48f6b5715cbe0ab819630019c36399d9bd404bf0f6bd7597a02`. All59 literal original45A/14G rows compare exact with the prior plan. No moving source substitutes for this snapshot.

No code, plan, source, controller, fixture, tracker or runtime changed or ran in this review. Actual successor build/tests/check/lint, installed Native/Python/CLI artifacts, two-family Word saves/reopens, max37 names, SDK2019/2021 all-errors, Q28, typing, packages, WASM, hash and integrated acceptance remain pending where not actually qualified. Return control to the separately scheduled phase.
