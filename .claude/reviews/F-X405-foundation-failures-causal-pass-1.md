# F-X405 foundation failures causal pass1

Independent assessment of the two failed lower foundation bodies, not a full working review. Findings:2 defects,0 smells,0 nitpicks. Q1742 is a new test-oracle defect. Q1743 is a product defect in the new contextual raw-publication branch. No additional finding is inferred from unvisited assertions.

## Evidence and scope

Authenticated all138 members of F-X405-foundation-native-preparation3-20261201/EXECUTION-MANIFEST.json, SHA4c7287d9038e6742642828f2309c577f8590d907e3427fa0618e62e714407015. The actual outer receipt records owned15271, actually waited exit1, all16 children END and lane RELEASED. Actual versions, CHECK, fresh BUILD and all six catalogues succeeded. BODY1/4/5/6 passed. BODY2/3 each ended ordinary101. This is actual behavior, not a compiler failure or blanket RED.

Authenticated the Source7 twenty-member packet and matched all355 source-map entries to the frozen worker. Its claimed Base is f6f3153bf6aa2f0dd0b4dae4dc9783deb3086d5e. Root plan89645b8dbd9bcd6ae9156b622e23c5221abcf2a26e3300f8cc42daa56e02abf1 is operative. Source7 text is77e238b0 plus the exact template_capture local rename, as pinned by the Source7 image. Current source and the actual execution receipts determine the reviewed epoch, not checkpoint6's historical CHECK.

Reviewed only fx405_body_metadata_lifecycle, fx405_raw_publication_forwards_maps_and_shared_accounts and their relevant implementation/Base paths. I did not author these two foundation controls. The original thirty-row F405 material I authored is outside this independent assessment. No baseline executable was run, and no historical baseline runtime success or failure is claimed. No source, scratch, target, compiler or runtime action was performed in this pass. Ordinary git show supplied Base source in memory.

## D1, Q1742: full Body equality rejects inherited implicit portrait serialization

The failing assertion at crates/rdocx-oxml/src/document.rs:16974 compares the whole reopened Body to the declaration-only input Body. The actual raw panic shows the same retained xmlns:k record and the same complete Letter geometry/margins. Its difference is parsed orientation=None versus original orientation=Some(Portrait). This is not evidence that the new Body namespace record was lost.

The source chain is exact. The self-closing Body reader uses CT_Body::new at document.rs:16292. That constructor installs CT_SectPr::default_letter at document.rs:15351, whose explicit portrait is at document.rs:11934. The section writer emits orient only for Landscape at document.rs:13815. The parser starts with empty orientation and assigns it only when the orient attribute exists at document.rs:11875 and document.rs:12777. Thus an empty Body's default Letter section is serialized with implicit portrait and reopens with no explicit orientation value.

This behavior predates F405. Base document.rs:15450 already used CT_Body::new for the empty Body. Base default_letter at11141 and parse_page_size_attributes at11971 are byte-identical to their current functions. Their SHA256 values are respectively0a9a4a96aebc87a9f49e5bdc039bfffdb24b132c38a7d54c4c30c324cf5e41e7 and4ed01709dc07a005a74b228272799186977aec68039403a6353bb31725044eec. Base writer13026 also emitted orient only for Landscape. The new equality test presumes an exact Option-shape round trip the old writer never promised.

Recommendation: repair the new oracle to preserve strict Body root-record/currentness and actual section geometry observations while separately asserting the source-derived implicit-portrait canonicalization. Do not change the old section writer/parser or Body equality merely to satisfy this test. Keep every original literal and earlier lifecycle assertion. The declaration serialization and namespace-presence assertions before16974 actually completed. The final CT_Body::new().root_attributes None assertion after16974 is unvisited, not failed.

## D2, Q1743: new Some-parent closure plans against a legacy implicit binding

The new contextual branch at crates/rdocx-oxml/src/text.rs:777 plans retained namespace insertion when scoped_publication and capture=Some. It selects destination.retained_raw_bindings_for at text.rs:784. That view uses genuine declarations only if a paragraph frame exists, otherwise it falls back to bindings_for at text.rs:563. bindings_for calls bindings, which inserts an implicit w=W_NS when no such actual declaration exists at text.rs:648. This legacy convenience is therefore allowed to suppress an insertion needed by the actual output.

The final meaning check uses a different authority: check_raw at text.rs:748 compares against genuine_bindings_for at text.rs:756, whose declaration-only behavior is explicit at text.rs:543. retained_binding_plan removes each required binding already present in the supplied destination at text.rs:31583. The implicit w can make its roots empty. The existing emit_retained_roots_mapped_in then returns the original unclosed bytes at text.rs:31665. The old check correctly rejects the remaining external w use against the genuinely empty destination at text.rs:31987.

The actual failed test supplies a real explicit original slice containing w=W_NS and a fresh inherited numeric parent, then writes its actual mapped source through a bare writer at text.rs:33723 and text.rs:33730. No paragraph-frame operand is installed by this control. The actual Err is exactly retained raw XML namespace meaning would change. This is the predicted planning/check authority mismatch. It is not a zero-budget failure: the body already passed its foreign-override output, map offsets/origin, exhausted-parent and zero-parent assertions at text.rs:33708 through33721.

The approved contract deliberately adds retained-root planning/emission before this final meaning check. Plan .claude/plans/F-X405-design.md:1123 identifies that exact missing-declaration operation. Its original/destination separation at1132 and actual effective destination requirement at1140 prevent treating a legacy implicit w as a genuinely emitted declaration. Consequently this failure is not an incorrect demand that an unchanged old check accept unbound output. The new operation was selected to insert the needed declaration before that true old guard.

Base text.rs already had the declaration-only check_raw and the legacy implicit-binding view. Its old write_raw at762 prepared only foreign-Word policy and then ran that check. The defect is the new Some-parent closure branch's use of the legacy destination view. The old capture=None behavior is deliberately separate at current text.rs:788. Do not globally redefine retained_raw_bindings_for or weaken check_raw_namespace_meaning, because other old legacy consumers retain their established interpretation and refusals.

Recommendation: correct only the new active Some closure's actual destination operand so planning and its final declaration-only check use the same genuinely emitted namespace authority. Retain its explicit original-input slice, local-declaration precedence, map transport, same numeric parent and old Result ordering. Preserve legitimate old namespace-change/unbound-prefix refusals and the entire None legacy branch. Do not add a fake paragraph scope, implicit source authority, another parser/getter or quota to make the fixture pass.

The assertions after33730 are unvisited: closed output/map/origin checks, root namespace resolution, exact closure-byte charge, final no-change-map case and mapped-sink consumption/refusal controls. Their expectations are not qualified by this run. No cause is asserted for them before execution reaches them.

## Disposition

Q1742 requires a bounded test-oracle correction. Q1743 requires a bounded active-context product correction with the retained real namespace guard and legacy None control. These are separate changes to assess before a successor execution. No fix or fresh candidate was authored during this review. All other six-body outcomes retain their exact epoch and scope, and full provider/LOCAL/reader/consumer/HLD/working/scoped/final obligations remain pending.

Review ended at this report.
