# F-X405 Q1739 affected source pass 1

Independent narrow applied-source review. Defects0, smells0, nitpicks0.
Only this report was written. No source, scratch candidate, progress, plan,
HLD, Cargo, target or runtime change was made. The reviewer did not author F405.

## Bound material

Authenticated all20 members under the actual files envelope in
.claude/scratch/F-X405-Q1739-capture-name-source7-20261201/MANIFEST.json.
Manifest SHA256 is9ca8553e8d580a2a27cf841248da271a731bfb7c1c120898764df4d500346b4b.
Checkpoint6 and failed foundation execution30/8d58a8ef receipt pins in
BINDINGS.json were independently checked. The complete source beforeimage is
byte exact checkpoint6's after/crates/rdocx-oxml/src/text.rs. The operative Root
contract remains89645b8d, distinct from historical worker9e356 and Basef6f3153b
(SOURCE-IDENTITY.json:2). This review covers only the stated rename delta.

## Actual failure and correction

The preserved actual CHECK stderr identifies E0308 at text.rs7340, repeated for
lib and lib-test, where Some(capture) expected &ParseCaptureWork but resolved to
Option<Arc<Mutex<TemplateWordCapture>>>
(.claude/scratch/F-X405-foundation-native-preparation1-20261201/EXECUTION1/CHECK.stderr:2).
That is a real name shadow in the existing changed normalization body, not a
behavioral failing oracle. The old capture local at source7/text.before.rs:7332
shadows the true Body parameter at source7/text.before.rs:7285.
Here source7 abbreviates the immutable Q1739 packet directory above.

The new local at source7/text.after.rs:7332 is template_capture. Its sole adjacent
lease use at source7/text.after.rs:7334 is renamed consistently. The old actual
template capture clone and TemplateParagraphTextLease remain at the same stage,
with the same argument, borrowing and drop order. The genuine Body parameter
Some(capture) at source7/text.after.rs:7340 is unchanged and now resolves to the
original normalization parameter. The ordered mapped writer's Body operand
remains the existing separate contract, not an output ledger or template lease.

Independently replayed the exact two-line block substitution and full inverse.
No other byte changes in text.rs. One other same-named template capture local
outside this block is preserved, rather than renamed globally. Every original
literal, fixture, assertion, branch, old Result and subsequent lease drop is
therefore unchanged. No producer, Source, registry, model collection, quota or
new public/private interface is introduced by this delta.

## Preservation and qualification limit

SOURCE355.before.json and SOURCE355.after.json differ only at
crates/rdocx-oxml/src/text.rs. All355 current worker source hashes, all355 modes,
configuration30 and HLD5 independently match the sealed packet. The current
worker text equals text.after.rs. The progress afterimage retains the complete
beforeimage prefix. The two-line inverse recovers the exact checkpoint6 source,
not an approximation based on removed diagnostics.

The packet's standalone syntax and whitespace checks are static only
(SYNTAX.json:2). No fresh CHECK, catalogue or body was executed by this review.
The failed foundation's BUILD and six behavior catalogues/bodies remain
unvisited, as recorded at HANDOVER.md:3. This source correction is consistent
with the actual compiler frontier, but does not claim that current compilation
or any behavioral body has passed. A fresh independently assessed finite
capture and Root execution grant are still required. Full implementation,
LOCAL, HLD and provider/final obligations remain pending.
