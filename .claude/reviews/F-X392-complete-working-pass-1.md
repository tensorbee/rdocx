# F-X392 complete working microscope pass 1

Defects: 1. Smells: 0. Nitpicks: 0. Existing Q1574/Q1575/Q1576 debts remain separately recorded.

## Reviewed scope and independence

Reviewed the complete eight-file working diff at worker `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x392-codex`, branch work/f-x392-codex, Base/HEAD e605fd10ca30d7b2f9a578a522792dc515aabd73. The diff is1390 insertions and39 deletions: comparison.rs, the existing Python and CLI test carriers, and exactly five approved HLD files. Read the generated/canonical microscope instructions, approved mechanism/finite literals/caller obligations, progress, relevant existing readers/observers/publication paths and actual qualification records. Shared tables record in-progress and the completed F406 source integration is a Base ancestor.

I did not author the current F392 production, new Native/Python/CLI carriers or five HLD edits. I authored earlier diagnostic/data helpers and older F406 tests. Those unchanged helpers are not independently self-approved here. Prior narrow material, helper and runtime reviews are consumed at their exact scope, not substituted for this working review. Only this report is written. No compiler, test, helper import, product execution, source/HLD edit or target action occurred.

The governing Root plan is ae7e2749a716d7fa0ab404cb040a88c917b0bd4d8f97be9ff4d453051cf1415d. The worker's2fa claim snapshot is explicitly historical and current-plan acknowledgement is in progress. Exact reviewed source identities are:

| File | SHA-256 |
|---|---|
| comparison.rs | 7260a22f9f73df1575f9d1d94466b0b7ea1621c4dcee07ba5d6dfa4b9ff376dc |
| Python test_core.py | 8cc8a2bd232c6ca269e965b9cd327028bf4c863564650fab8190ac6a59949782 |
| CLI integration.rs | f559bf02f5906ea185c02d86b793d090e4022fe5e92756c8a798482ae09eb9cd |

All source citations below refer to that pinned worker unless explicitly identified as the governing canonical plan.

## D1 added guard work and retained storage are not fully observed as contracted

`.claude/plans/F-X392-design.md:252`, governing canonical Root plan.

`crates/rdocx/src/comparison.rs:4704`

`crates/rdocx/src/comparison.rs:4669`

The approved work paragraph explicitly requires counting the new note reads/parses/copies, normal maps/intersection, candidate inventory/site vector, ancestry visits and retained bytes in applicable existing observations, including repeated references and depth. The implementation performs these operations, but neither the new guard nor the changed collector accounts for substantial new work/storage:

- FootnotePart::of at4443-4473 copies each note part into an owned String. Its parser at4477 builds owner records, namespace bindings and duplicate-ID state. normal at4515 builds each BTreeMap. These are ordinary private allocations, not observed typed-model clones.
- The new guard at4704-4721 retains both parts, both maps, common and moved sets while collecting complete candidate sites. No observation records these new copied bytes or collection sizes/capacities/lifetimes.
- The added Some-only loop at4669-4689 walks every real ancestor for each selected reference and grows the moved-ID set. Those actual visits and storage are not added to an applicable observation. The new tests have no guard-specific work/storage assertions.

This conclusion is not based solely on absence of a counter call in the guard. I traced the reused implementations. XmlTree::parse/parse_in_scope at `revision.rs:3774` through3887 and push_element at5715 construct the tree, namespace copies, names and revision metadata without updating the existing F404/F406 observer. That observer is defined at306-350 and updated in separate paragraph-move/extraction paths, such as2516, not by these generic parse/guard operations. SnapshotFacts visit counters belong to snapshot_facts at3045, which this guard does not call. OpcPackage::get_part at `oxml-opc/src/package.rs:1175` borrows bytes and does not account for the subsequent String copy, maps, sets or ancestry walk.

There is real partial existing coverage: admitted_story_elements at `revision.rs:2985` calls scan_story_owners. The latter enters Native row2 at `document.rs:21883`, counts actual event extent at21933 onward and owners at22048, then leaves at22066. That accounts for its reused admission scan when the existing observation is enabled. It does not account for the separate XmlTree parse, two note copies/maps, common/moved sets or added ancestry walk. Existing typed model/OPC clone and write observations likewise do not count these private operations merely because the comparison is staged.

Complete the promised accounting at actual executing sites using the applicable existing observation mechanisms and minimal private plumbing. Preserve all old caller behavior and public observation contracts. Qualify reached-prefix zero/nonzero behavior for empty new IDs, absent parts and empty intersection, plus actual repeated-reference/depth visits and retained/copy/storage demand on success and error. Do not invent Source credit, a new quota/public counter API, a worst-case constant HashSet claim or a fake zero-work result. Future RSS/final-resource measurements cannot replace the contract's deterministic work observations. This is a source/test contract gap, not an established functional failure or measured resource overrun. It must close before completion.

## Correctness, XML and old-caller preservation

The late call at `comparison.rs:1793` follows all old comparison/destination checks and the projected-noop return, immediately before the sole commit. comparison_input at3465 prepares staged clones. The guard borrows those actual prepared inputs and candidate. Empty new IDs return before note reads, absent parts and empty common normal IDs exit at their reached prefixes. normal classifies omitted/explicit-normal signed IDs, excluding special/empty/unknown definitions. The final decision is intersection with actual moved owner IDs, not total references or payload equality.

The Some-only observation uses each admitted reference's existing tree, immediate qualified run and complete physical ancestors. It requires admitted Word metadata with matching moveFrom/moveTo kind and actual new-ID membership. Old nearest paragraph/revision fields remain intact. It does not stop at the nearest paragraph, infer identity from text/author/counts or change namespace admission. Complete collection errors precede the new compatibility decision. Trees/maps/sets are local and drop before publication or error return.

Mechanically reconstructed the entire production prefix against Base after removing only the declared late call, new helper, Some observation and argument migrations. Every other production byte is unchanged. All37 original calls now explicitly select None,13 production and24 test. Existing site production/admission/error behavior on None therefore remains unchanged. The complete old Native test/tail restores after removing the new contiguous F392 block and reversing those24 test migrations, apart from a blank separator. Both Python and CLI old files remain exact prefixes of their appended carriers.

No new untrusted indexing/arithmetic hazard was found in the added code. Ancestors are indices from the same parsed acyclic tree and existing admitted vector. No XML writer, schema child order, unmodelled payload, relationship, custody marker, note identity, producer alignment or resolver policy is changed. No new public API, module/file, type hierarchy or speculative generic construct is introduced. Structural assessment found no smell.

## Consumers and evidence applicability

Python's real staged compare at `rdocx-py/src/document.rs:15270` calls Native at15286 and publishes/installs only after success. Error::Other retains RdocxError translation at lib.rs131. CLI calls Native at `rdocx-cli/src/commands.rs:2037` before output publication at2060. The shared exact error, signatures/defaults/options and held/output behavior are therefore owned by Native, not duplicated binding-side predicates.

Authenticated actual Native packets109/115/86 and their copied artifacts/raw results. The four focused bodies passed under manifest2fa35a0b. The remaining cohort7e8110f1 supplies mandatory new-after, exactly96 distinct complete passing mode cells and repeat1/2 success, while preserving its actual Q1559 fixture failure and unvisited tails. The corrected P6 cohort608d13b2 supplies three passed bodies on exact7260, including actual after7/8/9 and new8/9, old timestamp/options/owner/staging errors and Main-ignore/projected-noop controls. These ten distinct passed carriers retain their exact source epochs and unchanged-production applicability. The failed allocator premise is not a product RED.

My separate actual installed review85e34a08 authenticated epoch3's226-member archive, actual wheel/wrapper/extension/RECORD identity, nineteen END0 children and forty executed cases with zero skips/errors/failures. CLI reviewfc0e51cd authenticated74 members, seven END0 children, two passing bodies and the source-derived106 nested commands. The four synthetic input packages and eight roles are independently fixed and shared, not learned from outputs. Installed held paragraph/run/note/revision handles and CLI absent/preexisting output cases are real consumer assertions.

The seven compiled omissions and same-selector restored healthy passes are independently qualified in review91fa248c under final424-member archive3de61dc0. Every mutation has its intended semantic frontier, not101 alone, and actual restoration follows child END before the next case. Q1575's original ROOT.log manifest-ordering defect is explicitly preserved, with only the post-process Root archive qualifying complete custody. None of this replaces D1's absent work observations.

## Old domains, HLD and pending gates

The named existing F391/F406/F287 controls remain present and preserved, including ordinary_note_signed_alias_and_reference_domains_preserve_actual_owners at32477, ordinary_note_ancestry_requires_every_actual_reference_wrapper at32589, actual second-comparison destinations at32945, issue430 note-part atomicity at45237 and f406_pair_note_immediate_input_and_publication at64046. Their None paths and underlying resolver grammar are unchanged. This source proof does not fabricate fresh execution of those bodies on this artifact. The approved finite old-domain/selector/legacy/V1/closed-owner local qualification still needs an explicit evidence-applicability disposition before LOCAL, consuming applicable existing proof or actual narrowly affected controls. No full-suite replay is demanded here.

All five plan-listed HLD changes are confined to the existing F392/note-comparison subsections. HLD03 states physical common-owner/new-move identity and late atomicity. HLD04 preserves complete same-tree inventory and unchanged custody/relationships. HLD10 states the shared exact error/options and explicit behavioral compatibility/SemVer debt. HLD12 retains fixed shapes, successful destinations, intended sensitivity/restoration and resource/native/final distinctions. HLD14 records F406 and retained original debt. Existing F406 intent is not replaced and no final acceptance is claimed.

Known Q1574 is the preexisting imported F295 gap-marker warning, not a warning-free result or growth success. Known Q1576 records actual fmt exit1 and blocks scoped readiness until bounded formatting and its required check pass. No duplicate finding is opened for either. Strict/scoped verification, intentional behavior-labelled commit, prepare/integrate, actual successful-domain Word/schema qualification, original45A/14G, RC3, independent Q28, source/lifetime/resource riders, immutable49/seven samples, family compatibility/WASM/package and final sprint gates remain pending as canonically assigned. An already refused comparison has no new pending output to reopen or resolve.

Correctness, panic, OOXML preservation, shared consumer and structural review found no additional defect, smell or nitpick. Tests/evidence support the bounded behavior and sensitivity claims stated above, while D1 blocks full contract closure. This review does not waive final riders or approve completion.

Defects: 1. Smells: 0. Nitpicks: 0. END.
