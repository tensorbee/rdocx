# F355 staged Arc sharing, contract pass 2

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: Q390's naming correction is complete at the supporting-note level. The retained proposal remains a source-supported smaller candidate with explicit unperformed equivalence obligations. No Arc-sharing source selection, implementation, runtime equivalence, public API, preallocation/funding proof or B1/B2 approval follows. The reviewer authored neither proposal generation nor its correction.

## Authentication and exact correction

Independently authenticated the complete revision2 proposal at SHA-256 c2cb5f628dfc1079ceb0783c7db05a67075b8befeab928c6ad466f8e646f22d0 and all four members listed in STAGED-ARC-SHARING-V2-PACKET/MANIFEST.sha256. That manifest hashes to a57c309c64c9a83ecf863f70721c35a7596b5606f4bb987e757f8b8209e6ea56. The actual focused unified diff reconstructs the entire revised proposal exactly from the preserved original. The original4688f9ed proposal and pass1 report2b1e5492 remain unchanged. Evidence: `.claude/scratch/F-X355-current-design-20261120/STAGED-ARC-SHARING-V2-PACKET/PROOF.json:1`, `MANIFEST.sha256:1` and `v1-to-v2.diff:1` in that packet.

The actual change names Revision::template_text_mut and cites its declaration at930 and Arc::get_mut access at939. Direct canonical source confirms both. The distinct accepted_run_segments_mut path retains its make_mut operation at951. Thus the previously described ownership distinction is now attached to the correct callable, without a semantic proposal change. Evidence: `.claude/scratch/F-X355-current-design-20261120/STAGED-ARC-SHARING-PROPOSAL-v2.md:56` and `crates/rdocx-oxml/src/revision.rs:930`, `:939`, `:951`.

Other changed text is limited to the Q390 acknowledgement and refreshed sole-plan/progress pins. Every product pin and the supporting Field clone-frontier note pin is unchanged and authenticates against direct canonical reads. The current sole plan and progress explicitly adopt this naming-only correction while retaining all approval boundaries. Evidence: proposal revision2 at `:5` and `:82` through line94, `.claude/plans/F-X355-design.md:178` and `.claude/scratch/F-X355-progress.md:39`. No mutable private F358 source or held tree was inspected.

## Retained candidate and limits

The candidate remains only retention of the actual loop Arc at the existing post-serialization staging assignment. The content argument and loop item are still actual Arc slots, and other producers remain distinct. All staged consumers, current COW routes, uniqueness-sensitive installation, Field/source/address and inner-Arc consequences, and Weak proof lifetime requirements retain their original text. The first-pass source assessment remains applicable because those product inputs and claims are unchanged. Evidence: `crates/rdocx/src/document.rs:11643`, `:11683`, `:11759`, `:26321`, and proposal revision2 at `:7` through line66.

The note still requires real ordinary/scoped mutation, receipt/refusal/error, generation-retention, first/repeat/fallback serialization and no-leak contrasts. It does not substitute equality for owner identity, a shared staged model for successful read facts, or clone elimination for Field/copy funding. Complete emitter bounds, byte/cache preallocation, later COW clone bounds and same-operation conservative/final funding remain unproved. Evidence: proposal revision2 at `:68` through line80.

No defect, smell or nitpick is manufactured from those acknowledged future obligations. Only this fresh report was written. No source, compiler, tests, runtime, remote or process action occurred. Review ends without remediation.
