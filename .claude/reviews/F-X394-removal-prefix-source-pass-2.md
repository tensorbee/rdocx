# F-X394, removal-prefix source, pass 2

## Verdict and independence

Defects: 0. Smells: 0. Nitpicks: 0 within this changed tests-only source proposal.

This independently assesses the proposed Q335/Q336 remediation, not an actual successful compilation or body. I authored no F394 plan, source, fixture, oracle, application or execution. Prior independent contract/source assessment gives no implementation ancestry. Only this assigned review is written. The formal story remains pending and the sole plan remains draft. This bounded pre-application review does not approve the feature or replace its eventual microscope and verification.

P denotes `/private/tmp/s961-f394-removal-prefix-source-proposal2`. A denotes `/private/tmp/s961-f394-removal-prefix-source-author2`. S denotes `/private/tmp/s961-f394-removal-prefix-source1`. D denotes P/PROPOSED/crates/rdocx/src/document.rs. L denotes S/crates/rdocx-oxml/src. J denotes A/HISTORY/ACTUAL-FAILED-RUN1.

Read both handovers first, full reports/model trace, Root direction2, preserved/current references, original nonzero compiler records and genuine tool history, current relevant model/producer/reopen paths, complete forward/inverse diff and byte correspondence, original contract/variant records and prior independent source report. Repository workflow and review-only restrictions apply. Inspection used text, JSON, hash/stat and ordinary byte reconstruction only. No candidate parser, AST, compiler, import, helper, test, probe, runtime, Cargo or session wait occurred.

## Authentication and preserved failure

| Subject | SHA-256 |
|---|---|
| P/MANIFEST.json | `5cf875eed52ab03005cb5b770a94dbfe46028fe63d5aa7566ebd0e178fddc846` |
| P/HANDOVER.md | `92640cece1a39bcc6f289db6b6c915e3b601f9ad2b0c3dc12610b2524d389828` |
| A/MANIFEST.json | `c31069c8b32090280a0140af539e179cac8b6dda317dbdea6baed63c5add9b43` |
| A/HANDOVER.md | `4f3a56ddf029cabbe3e460c136d98f61be971b7fb4a794ad778440d4649bb48d` |
| Native before,4653646bytes | `6493592bbea66d138350e8c92ff116900b4e5725bbe815abb533906263838f67` |
| Native proposed,4657346bytes | `89d1d264c254296f097cbdb4ed89e4dc0507f5f1b6727254dc47e7899427b0dd` |
| Unchanged comments,335043bytes | `49e5c6826a44a4b710b4dfd743214f0885231566674816562829721d970241d4` |
| Preserved actual Source catalog | `2ada48d28c20470fd0dc1a685c14d24b8b892f3518284d26304b09c5da919d1b` |
| Retained adopted case contract | `11a3287a33f40d4bf680b97c8aa8db9135a1581d0a1779572ad6ddd3cebdc80d` |
| Retained variant contract | `186cac5da56f2a1f2668fd6fbdef4fda79b09a6149452cfc58d127581ca8225f` |

Independently authenticated all24proposal payloads/nine descendant directories and5657author payloads/180descendant directories, complete regular single-link membership, full declared physical/hash rows, integer nanosecond times, all directory rows and seal hashes. Only the declared MANIFEST/SEAL envelope exclusions exist. All four preserved histories match their original physical/hash rows and copied bytes: current Source5513files/146root-inclusive directories, failed run25/2, original proposal62/14 and application10/2. All5512unchanged source peers also independently match their full current rows/hashes. Original Source and prior evidence remain unchanged.

The complete original JSONL contains exactly the seven compiler errors copied into P/ACTUAL-PRIOR-COMPILER-ERRORS.json. They comprise five E0308 RawXml vector mismatches, one E0277 Box/vector comparison and one E0369 glossary equality. Genuine transcript history has launch b0e775/session62040, ten pending waits and the eleventh wait's actual317489exit101. Original pending OBSERVATION is retained rather than silently relabelled terminal. J/BUILD-RESULT1.json:18 records returncode101 and J/CARGO1-STDERR.log retains the seven-error compilation failure. No body ran. These errors remain historical actual failures, not passing results or intended sensitivity kills.

All nine owned hunk pairs were independently reconstructed in both complete directions. Their old/new byte ranges and hashes agree, all equal intervals match, forward equals the complete proposed Native image and inverse equals the complete actual original. Both reconstructed proof artifacts and A/FINAL-PROPOSED match. Every change lies inside the existing inline test at D:59195. The2378629-byte prefix before that test and2247640-byte suffix after it remain exact. Comments and every lower file are unchanged. No source module, trait, equality implementation, dependency or product API is introduced.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Concrete operand repair

L/document.rs:10167-10176 defines RawXml as Box<Vec<u8>>. D:59499/:59513/:59527/:59529/:59637 now supplies Box::new around the five exact existing vector expressions. The literal XML and actual image-ID payloads are preserved. The fifth site remains the G0 sentinel rather than a different route. The comparison at D:59543 dereferences the retained boxed vector through as_slice and compares it to the exact authored raw vector's byte slice. It checks complete length/content, with no formatting, normalized payload, regenerated expected bytes or removed ownership assertion.

W0's original typed started-border refusal/message and writer-only prefix remain at D:59507-59509. A0 retains the actual unresolved entity, original decoder message requirement and writer-success/attribute-attempt prefix at D:59513-59520. I0/I1 retain real embed_image, actual resolved IMAGE target ownership, exact PNG bytes, shared-survivor versus last-reference distinction and unrelated-part assertions at D:59523-59553. Boxing changes representation to the existing concrete type, not the intended public or internal behavior. Actual compilation and these fixture premises still require later evidence.

## Concrete glossary oracle

L/glossary.rs:118-139 gives CT_GlossaryDocument and CT_DocPart no whole-model PartialEq. L/glossary.rs:143-154 exposes exactly eight supported property fields. L/document.rs:13507-13518 already gives complete CT_Body PartialEq over content and sect_pr. The replacement therefore uses existing concrete capabilities rather than changing product equality to satisfy a test.

D:59302-59320 explicitly distinguishes None/None, Some/Some and a presence mismatch. Some/Some requires original Arc identity, equal cardinality, all eight supported property values and complete bodies. The retained original Arc is immutable ordinary data, with no newly introduced interior mutability. Pointer identity on rollback retains the exact owner and its private lexical state. Existing receiver/document/package/content-type/relationship/identifier/comment/dirty checks before and after that match remain exact. This removes an ill-typed operation without weakening rollback into a mere count or serialized-output check.

The G0/G1 fixture at D:59396 constructs a real building block, saves its package, injects a LOCAL paragraph with the genuine independent thread graph and reopens it. The new preconditions at D:59617-59635 require actual Some glossary ownership, equality with the independently resolved comment owner, exactly one entry and authored literal name/style/category/gallery/types/behaviors/description/guid. The expected values follow the unchanged BuildingBlock fixture and S/crates/rdocx/src/building_block.rs:252-267. The initial empty property/body source at L/glossary.rs:372-380 does not introduce an AutoText type. The premise also requires one LOCAL paragraph and absent section properties. These are proposed discriminating premises, not claimed observed model values.

D:59649-59665 requires the same logical glossary part/comment owner, equal entry cardinality, all eight properties and complete CT_Body values after the real operation. typed_before holds the actual original Arc, giving a stable complete supported-content oracle independent of the post-operation model. Existing whole glossary XML equality, local definitions/companion graph and bytes, nine local markers, main-thread retain/remove split and unrelated package assertions remain mandatory alongside it. No expected property or body is derived by serializing the post-operation result.

Success properly has no Arc::ptr_eq requirement. The actual removal calls prepare_and_reopen_staged at S/crates/rdocx/src/document.rs:44131. Its prepare/reopen route starts at:31423, and actual opening loads the glossary at:30500 and installs glossary.map(Arc::new) at:30628. Successful logical/content retention must survive that allocation boundary. The proposal neither mistakes a fresh allocation for a failure nor promises that all possible implementations must allocate freshly. The separate rollback Arc assertion has a different lifecycle purpose.

The additional Arc retention and optional logical-name clone occur before D:59644's armed run. Added literal/property/body traversals are setup/oracle work outside that measurement. They are real additional test work, disclosed in P/MODEL-TRACE.md:17. No production allocation/visit counter, ledger field, reset, prewarm, pause or observer call changes. Body/borrow/type feasibility is assessed from current source only, not a substitute for an actual compiler result.

## Preservation and retained barriers

The fixed64-event ledger, two owner rows,30/40successful event sequences, actual producer hooks and compound expressions remain exact outside the changed test intervals. All twelve cases O0/P0/S0/W0/A0/I0/I1/U0/T0/T1/G0/G1 remain. No denominator, expected count, original partial-thread error, package/marker/thread assertion or literal S0/U0 oracle was removed. Existing STAGING_WORK_PAUSED semantics and old meters remain unchanged. The preserved adopted case contract and duplicate/bypass variant contract equal their original proposal bytes. The variants still require actual intended body sensitivity and exact restoration, not a compiler failure.

Both genuine after-only writer and after-only attribute failure partners remain explicitly unresolved at P/REPORT.md:15. Source2 supplies no such outcomes. Actual Root application, new no-run build with strict diagnostics, nonempty exact discovery, complete body/fixture premises, intended sensitivity kills/restoration and different independent actual assessment are pending. This review provides none of those observations.

All formal F298 LOCAL/provider ancestry, B1/B2/B3/B4,14A,eight100/400calls,ten public operations,separate open/save,79/5,local0/general1,Q291,geometry-only and broader resource/product contracts remain. No full formal feature, provider, integration/HLD, Native/Python/Word/bindings/CLI, immutable49baseline, CI/SemVer/F-X321/full verify/sprint review/close credit is earned by these source-only repairs.

Only this review file was written. No fixes, source/canonical/shared/Git/custody mutation, actor/grant, construction script, execution, cleanup or held-tree read occurred. End this pass with0defects,0smells,0nitpicks and return control to Root. END writer lease.
